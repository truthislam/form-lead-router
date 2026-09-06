/**
 * FORM LEAD ROUTER
 * ----------------
 * One HTTP endpoint that turns a website contact-form submission into a task
 * in your task tracker, with an optional email notification and an optional
 * follow-up calendar event. Point any form's POST at this Worker (directly,
 * or through a same-origin proxy on your own site) and it does the rest.
 *
 *   1. TASK      — creates a task in a ClickUp list (the tracker this ships with).
 *   2. EMAIL     — notifies you via Resend, or Microsoft Graph as a Tier 2 upgrade.
 *   3. CALENDAR  — optional Outlook follow-up event, via Microsoft Graph.
 *
 * Each step is independent and fails safely on its own — a broken calendar
 * integration can never stop a lead from reaching your task tracker.
 *
 * Runtime: Cloudflare Workers. No secrets are hard-coded; every credential is
 * read from environment variables / Wrangler secrets. See README.md and
 * .dev.vars.example for the full list.
 */

export default {
  async fetch(request, env) {
    const cors = {
      "Access-Control-Allow-Origin": env.ALLOWED_ORIGIN || "*",
      "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
      "Access-Control-Allow-Headers": "Content-Type, X-Shared-Secret",
    };
    if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });

    // GET /health — reports only whether each value is PRESENT. Never echoes a secret.
    if (request.method === "GET") return json(health(env), 200, cors);

    if (request.method !== "POST") return json({ ok: false, error: "Method not allowed" }, 405, cors);

    // Optional shared-secret auth. If SHARED_SECRET is set, every POST must present it.
    // Protects the endpoint from being used by anyone who finds the *.workers.dev URL.
    if (env.SHARED_SECRET) {
      const provided = request.headers.get("X-Shared-Secret") || "";
      if (!timingSafeEqual(provided, env.SHARED_SECRET)) {
        return json({ ok: false, error: "Unauthorized" }, 401, cors);
      }
    }

    const submission = await parseSubmission(request);

    // Spam honeypot: if the hidden "website" field is filled, silently accept.
    if (submission.website) return json({ ok: true, message: "Thanks — we'll be in touch." }, 200, cors);

    if (!submission.email || !(submission.first_name || submission.last_name)) {
      return json({ ok: false, error: "Missing required fields (name + email)." }, 400, cors);
    }

    // MOCK_MODE: prove the wiring with no credentials at all. Set MOCK_MODE="1" to
    // validate the payload and report exactly what it WOULD do, without calling
    // ClickUp or Microsoft. Useful for demos and for testing a new form end to end
    // before any client credentials exist. Never leave it on in production.
    if (truthy(env.MOCK_MODE)) {
      return json(
        {
          ok: true,
          mock: true,
          message: "Thanks — we'll be in touch shortly. (MOCK MODE: nothing was actually sent.)",
          received: submission,
          wouldDo: {
            task: `${taskTitlePrefix(env)}${fullName(submission)}${submission.business ? " — " + submission.business : ""}`,
            emailTo: env.NOTIFY_TO || env.MS_MAILBOX || "(NOTIFY_TO not set)",
            calendarEvent: `Follow up: ${fullName(submission)} — in ${Number(env.FOLLOWUP_OFFSET_HOURS || 24)}h`,
          },
          config: health(env),
        },
        200,
        cors
      );
    }

    const results = {};

    results.task = await safe(() => createClickUpTask(env, submission));

    if (hasResendConfig(env)) {
      results.email = await safe(() => sendResendEmail(env, submission));
    } else {
      const wantGraph = hasGraphConfig(env);
      let graphToken = null;
      if (wantGraph) {
        try { graphToken = await getGraphToken(env); } catch (e) {
          results.graphAuth = { ok: false, error: String(e && e.message ? e.message : e) };
        }
      }
      if (wantGraph && graphToken) {
        results.email = await safe(() => sendGraphEmail(env, graphToken, submission));
      } else if (wantGraph) {
        results.email = { ok: false, error: "Graph configured but auth failed" };
      } else {
        results.email = { ok: true, skipped: "No email provider configured. Set RESEND_API_KEY + NOTIFY_TO." };
      }
    }

    if (hasGraphConfig(env)) {
      let graphToken2 = null;
      try { graphToken2 = await getGraphToken(env); } catch { /* reported in results.email/graphAuth already */ }
      results.calendar = graphToken2
        ? await safe(() => createCalendarEvent(env, graphToken2, submission))
        : { ok: false, error: "Graph auth failed for calendar" };
    } else {
      results.calendar = { ok: true, skipped: "Graph not configured — calendar step is optional" };
    }

    const emailOK = results.email.ok && !results.email.skipped;
    const captured = results.task.ok || emailOK;
    return json(
      {
        ok: captured,
        message: captured
          ? "Thanks — we'll be in touch shortly."
          : env.FALLBACK_CONTACT_MESSAGE || "We could not record that. Please try again shortly.",
        results,
      },
      captured ? 200 : 502,
      cors
    );
  },
};

/* --------------------- config introspection --------------------- */

function truthy(v) {
  return v === true || v === 1 || v === "1" || String(v).toLowerCase() === "true";
}

function hasResendConfig(env) {
  return Boolean(env.RESEND_API_KEY);
}

function hasGraphConfig(env) {
  return Boolean(env.MS_TENANT_ID && env.MS_CLIENT_ID && env.MS_CLIENT_SECRET && env.MS_MAILBOX);
}

function taskTitlePrefix(env) {
  return env.TASK_TITLE_PREFIX || "Lead: ";
}

function health(env) {
  const set = (k) => Boolean(env[k]);
  const graph = hasGraphConfig(env);
  const clickup = Boolean(env.CLICKUP_TOKEN && env.CLICKUP_LIST_ID);
  const resend = hasResendConfig(env);
  return {
    service: "form-lead-router",
    mockMode: truthy(env.MOCK_MODE),
    ready: clickup || resend || graph,
    authRequired: Boolean(env.SHARED_SECRET),
    integrations: {
      clickup: {
        configured: clickup,
        token: set("CLICKUP_TOKEN"),
        listId: set("CLICKUP_LIST_ID"),
        assignee: set("CLICKUP_ASSIGNEE") ? "set" : "not set (no auto-assign)",
        status: env.CLICKUP_STATUS || "(list default)",
      },
      email: {
        provider: resend ? "resend" : graph ? "microsoft-graph" : "none",
        configured: resend || graph,
        notifyTo: env.NOTIFY_TO || "(not set)",
        resendKeySet: set("RESEND_API_KEY"),
      },
      microsoftGraph: {
        configured: graph,
        tenantId: set("MS_TENANT_ID"),
        clientId: set("MS_CLIENT_ID"),
        clientSecret: set("MS_CLIENT_SECRET"),
        mailbox: set("MS_MAILBOX"),
      },
    },
    allowedOrigin: env.ALLOWED_ORIGIN || "* (open — lock this down before launch)",
    followupOffsetHours: Number(env.FOLLOWUP_OFFSET_HOURS || 24),
  };
}

/* ----------------------------- helpers ----------------------------- */

export async function parseSubmission(request) {
  const ct = request.headers.get("content-type") || "";
  let data = {};
  if (ct.includes("application/json")) {
    data = await request.json().catch(() => ({}));
  } else {
    const form = await request.formData().catch(() => null);
    if (form) for (const [k, v] of form.entries()) data[k] = v;
  }
  const s = (v) => (typeof v === "string" ? v.trim() : "");
  return {
    first_name: s(data.first_name),
    last_name: s(data.last_name),
    email: s(data.email),
    phone: s(data.phone),
    business: s(data.business),
    message: s(data.message),
    website: s(data.website), // honeypot
    source: s(data.source) || "website contact form",
  };
}

export function fullName(lead) {
  return [lead.first_name, lead.last_name].filter(Boolean).join(" ") || "New lead";
}

async function safe(fn) {
  try {
    return await fn();
  } catch (e) {
    return { ok: false, error: String(e && e.message ? e.message : e) };
  }
}

function json(obj, status, headers) {
  return new Response(JSON.stringify(obj), {
    status,
    headers: { "Content-Type": "application/json", ...headers },
  });
}

// Constant-time string compare so the shared secret can't be brute-forced via
// response-timing side channels.
export function timingSafeEqual(a, b) {
  const enc = new TextEncoder();
  const bufA = enc.encode(a);
  const bufB = enc.encode(b);
  if (bufA.length !== bufB.length) return false;
  let diff = 0;
  for (let i = 0; i < bufA.length; i++) diff |= bufA[i] ^ bufB[i];
  return diff === 0;
}

/* --------------------------- Resend Email --------------------------- */

async function sendResendEmail(env, lead) {
  requireEnv(env, ["RESEND_API_KEY"]);
  if (!env.NOTIFY_TO) throw new Error("NOTIFY_TO is not set — where should lead emails go?");
  const name = fullName(lead);
  const html = leadEmailHtml(lead, name);

  const payload = {
    from: env.RESEND_FROM || "Lead Router <onboarding@resend.dev>",
    to: [env.NOTIFY_TO],
    subject: `New lead: ${name}${lead.business ? " — " + lead.business : ""}`,
    html,
    reply_to: lead.email || undefined,
  };
  const res = await fetch("https://api.resend.com/emails", {
    method: "POST",
    headers: { Authorization: `Bearer ${env.RESEND_API_KEY}`, "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(`Resend failed (${res.status}): ${await res.text()}`);
  return { ok: true, provider: "resend", to: env.NOTIFY_TO };
}

function leadEmailHtml(lead, name) {
  const rows = [
    ["Name", name],
    ["Business", lead.business || "—"],
    ["Email", lead.email],
    ["Phone", lead.phone || "—"],
    ["Source", lead.source],
    ["Message", lead.message || "—"],
  ]
    .map(
      ([k, v]) =>
        `<tr><td style="padding:6px 12px;font-weight:600;">${esc(k)}</td>` +
        `<td style="padding:6px 12px;">${esc(v)}</td></tr>`
    )
    .join("");
  return (
    `<h2>New lead from ${esc(lead.source)}</h2>` +
    `<table style="border-collapse:collapse;font-family:system-ui,Arial,sans-serif;">${rows}</table>` +
    `<p style="margin-top:16px;"><a href="mailto:${esc(lead.email)}">Reply to ${esc(name)}</a></p>`
  );
}

/* ------------------------- Microsoft Graph ------------------------- */

// App-only (client credentials) token. Requires the app registration to have
// application permissions Mail.Send + Calendars.ReadWrite with admin consent.
async function getGraphToken(env) {
  requireEnv(env, ["MS_TENANT_ID", "MS_CLIENT_ID", "MS_CLIENT_SECRET"]);
  const body = new URLSearchParams({
    client_id: env.MS_CLIENT_ID,
    client_secret: env.MS_CLIENT_SECRET,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });
  const res = await fetch(
    `https://login.microsoftonline.com/${env.MS_TENANT_ID}/oauth2/v2.0/token`,
    { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body }
  );
  const data = await res.json();
  if (!res.ok) throw new Error(`Graph auth failed: ${data.error_description || res.status}`);
  return data.access_token;
}

async function sendGraphEmail(env, token, lead) {
  requireEnv(env, ["MS_MAILBOX"]);
  const to = env.NOTIFY_TO || env.MS_MAILBOX;
  const name = fullName(lead);
  const html = leadEmailHtml(lead, name);

  const payload = {
    message: {
      subject: `New lead: ${name}${lead.business ? " — " + lead.business : ""}`,
      body: { contentType: "HTML", content: html },
      toRecipients: [{ emailAddress: { address: to } }],
      replyTo: lead.email ? [{ emailAddress: { address: lead.email } }] : undefined,
    },
    saveToSentItems: true,
  };
  const res = await fetch(
    `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(env.MS_MAILBOX)}/sendMail`,
    { method: "POST", headers: authJson(token), body: JSON.stringify(payload) }
  );
  if (!res.ok) throw new Error(`sendMail failed: ${await res.text()}`);
  return { ok: true };
}

async function createCalendarEvent(env, token, lead) {
  requireEnv(env, ["MS_MAILBOX"]);
  const offset = Number(env.FOLLOWUP_OFFSET_HOURS || 24);
  const start = new Date(Date.now() + offset * 3600 * 1000);
  const end = new Date(start.getTime() + 30 * 60 * 1000); // 30-min slot
  const name = fullName(lead);

  const payload = {
    subject: `Follow up: ${name}${lead.business ? " (" + lead.business + ")" : ""}`,
    body: {
      contentType: "HTML",
      content:
        `Lead from ${esc(lead.source)}.<br>Email: ${esc(lead.email)}<br>` +
        `Phone: ${esc(lead.phone || "—")}<br><br>${esc(lead.message || "")}`,
    },
    start: { dateTime: start.toISOString(), timeZone: "UTC" },
    end: { dateTime: end.toISOString(), timeZone: "UTC" },
    reminderMinutesBeforeStart: 60,
  };
  const res = await fetch(
    `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(env.MS_MAILBOX)}/events`,
    { method: "POST", headers: authJson(token), body: JSON.stringify(payload) }
  );
  if (!res.ok) throw new Error(`create event failed: ${await res.text()}`);
  return { ok: true };
}

/* ------------------------------ ClickUp ---------------------------- */

async function createClickUpTask(env, lead) {
  requireEnv(env, ["CLICKUP_TOKEN", "CLICKUP_LIST_ID"]);
  const name = fullName(lead);
  const description =
    `New lead from ${lead.source}\n\n` +
    `Business: ${lead.business || "—"}\n` +
    `Email: ${lead.email}\n` +
    `Phone: ${lead.phone || "—"}\n\n` +
    `Message:\n${lead.message || "—"}`;

  // Built defensively: ClickUp rejects the whole request if a status name does not
  // exist on the list, and lists rarely share status names, so status is omitted
  // unless CLICKUP_STATUS is set (falls back to the list's own default). Same
  // reasoning for tags: an unknown tag 400s on some workspaces, so it's opt-in.
  const payload = {
    name: `${taskTitlePrefix(env)}${name}${lead.business ? " — " + lead.business : ""}`,
    description,
    priority: 2, // 1 urgent, 2 high, 3 normal, 4 low
  };
  if (env.CLICKUP_STATUS) payload.status = env.CLICKUP_STATUS;
  if (env.CLICKUP_TAG) payload.tags = [env.CLICKUP_TAG];

  // Assigning the task is what makes ClickUp email the assignee. With this set,
  // the Microsoft Graph email step becomes optional rather than required.
  if (env.CLICKUP_ASSIGNEE) {
    const id = Number(env.CLICKUP_ASSIGNEE);
    if (Number.isFinite(id)) payload.assignees = [id];
  }

  const res = await fetch(
    `https://api.clickup.com/api/v2/list/${env.CLICKUP_LIST_ID}/task`,
    {
      method: "POST",
      headers: { Authorization: env.CLICKUP_TOKEN, "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }
  );
  if (!res.ok) {
    const body = await res.text();
    if (res.status === 401) throw new Error("ClickUp rejected the token (401). Regenerate it in ClickUp > Settings > Apps.");
    if (res.status === 404) throw new Error(`ClickUp list ${env.CLICKUP_LIST_ID} not found (404). Check the list ID from the list URL.`);
    throw new Error(`ClickUp task failed (${res.status}): ${body}`);
  }
  const data = await res.json();
  return { ok: true, id: data.id, url: data.url };
}

/* ------------------------------ misc ------------------------------- */

function authJson(token) {
  return { Authorization: `Bearer ${token}`, "Content-Type": "application/json" };
}

function requireEnv(env, keys) {
  const missing = keys.filter((k) => !env[k]);
  if (missing.length) throw new Error(`Missing config: ${missing.join(", ")}`);
}

function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
