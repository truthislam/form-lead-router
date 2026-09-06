import { describe, it, expect, vi, beforeEach, afterEach } from "vitest";
import worker, { parseSubmission, fullName, timingSafeEqual } from "../src/worker.js";

function makeEnv(overrides = {}) {
  return {
    MOCK_MODE: "1",
    ...overrides,
  };
}

function postJson(body, headers = {}) {
  return new Request("https://example.com/", {
    method: "POST",
    headers: { "Content-Type": "application/json", ...headers },
    body: JSON.stringify(body),
  });
}

describe("timingSafeEqual", () => {
  it("returns true for identical strings", () => {
    expect(timingSafeEqual("secret", "secret")).toBe(true);
  });
  it("returns false for different strings", () => {
    expect(timingSafeEqual("secret", "wrong")).toBe(false);
  });
  it("returns false for different lengths", () => {
    expect(timingSafeEqual("short", "muchlonger")).toBe(false);
  });
});

describe("parseSubmission", () => {
  it("parses JSON bodies and trims strings", async () => {
    const req = postJson({ first_name: "  Ada  ", email: "ada@example.com" });
    const lead = await parseSubmission(req);
    expect(lead.first_name).toBe("Ada");
    expect(lead.email).toBe("ada@example.com");
    expect(lead.source).toBe("website contact form");
  });

  it("parses form-encoded bodies", async () => {
    const req = new Request("https://example.com/", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: "first_name=Grace&email=grace@example.com",
    });
    const lead = await parseSubmission(req);
    expect(lead.first_name).toBe("Grace");
    expect(lead.email).toBe("grace@example.com");
  });
});

describe("fullName", () => {
  it("joins first and last name", () => {
    expect(fullName({ first_name: "Ada", last_name: "Lovelace" })).toBe("Ada Lovelace");
  });
  it("falls back when both are empty", () => {
    expect(fullName({ first_name: "", last_name: "" })).toBe("New lead");
  });
});

describe("worker fetch — request handling", () => {
  it("responds to OPTIONS with CORS headers and no body", async () => {
    const req = new Request("https://example.com/", { method: "OPTIONS" });
    const res = await worker.fetch(req, makeEnv());
    expect(res.status).toBe(204);
    expect(res.headers.get("Access-Control-Allow-Origin")).toBe("*");
  });

  it("GET returns a health report without echoing secrets", async () => {
    const req = new Request("https://example.com/", { method: "GET" });
    const env = makeEnv({ CLICKUP_TOKEN: "pk_super_secret", CLICKUP_LIST_ID: "123" });
    const res = await worker.fetch(req, env);
    const data = await res.json();
    expect(res.status).toBe(200);
    expect(data.service).toBe("form-lead-router");
    expect(JSON.stringify(data)).not.toContain("pk_super_secret");
    expect(data.integrations.clickup.configured).toBe(true);
  });

  it("rejects methods other than GET/POST/OPTIONS", async () => {
    const req = new Request("https://example.com/", { method: "DELETE" });
    const res = await worker.fetch(req, makeEnv());
    expect(res.status).toBe(405);
  });

  it("silently accepts honeypot-filled submissions without processing them", async () => {
    const req = postJson({ email: "spam@example.com", first_name: "Bot", website: "http://spam.example" });
    const res = await worker.fetch(req, makeEnv());
    const data = await res.json();
    expect(res.status).toBe(200);
    expect(data.ok).toBe(true);
    expect(data.mock).toBeUndefined();
  });

  it("rejects a submission missing required fields", async () => {
    const req = postJson({ email: "" });
    const res = await worker.fetch(req, makeEnv());
    expect(res.status).toBe(400);
  });

  it("in MOCK_MODE, validates and reports without calling any integration", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch");
    const req = postJson({ first_name: "Ada", email: "ada@example.com", business: "Acme" });
    const res = await worker.fetch(req, makeEnv());
    const data = await res.json();
    expect(res.status).toBe(200);
    expect(data.mock).toBe(true);
    expect(data.wouldDo.task).toContain("Ada");
    expect(fetchSpy).not.toHaveBeenCalled();
    fetchSpy.mockRestore();
  });
});

describe("worker fetch — shared-secret auth", () => {
  it("rejects a POST with no secret when SHARED_SECRET is configured", async () => {
    const req = postJson({ first_name: "Ada", email: "ada@example.com" });
    const res = await worker.fetch(req, makeEnv({ SHARED_SECRET: "topsecret" }));
    expect(res.status).toBe(401);
  });

  it("rejects a POST with the wrong secret", async () => {
    const req = postJson(
      { first_name: "Ada", email: "ada@example.com" },
      { "X-Shared-Secret": "wrong" }
    );
    const res = await worker.fetch(req, makeEnv({ SHARED_SECRET: "topsecret" }));
    expect(res.status).toBe(401);
  });

  it("accepts a POST with the correct secret", async () => {
    const req = postJson(
      { first_name: "Ada", email: "ada@example.com" },
      { "X-Shared-Secret": "topsecret" }
    );
    const res = await worker.fetch(req, makeEnv({ SHARED_SECRET: "topsecret" }));
    expect(res.status).toBe(200);
  });

  it("does not require a secret for GET /health", async () => {
    const req = new Request("https://example.com/", { method: "GET" });
    const res = await worker.fetch(req, makeEnv({ SHARED_SECRET: "topsecret" }));
    expect(res.status).toBe(200);
  });
});

describe("worker fetch — live integrations (fetch mocked)", () => {
  beforeEach(() => {
    vi.stubGlobal("fetch", vi.fn());
  });
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it("creates a ClickUp task and reports success", async () => {
    fetch.mockResolvedValueOnce(
      new Response(JSON.stringify({ id: "abc123", url: "https://app.clickup.com/t/abc123" }), { status: 200 })
    );
    const env = { CLICKUP_TOKEN: "pk_x", CLICKUP_LIST_ID: "999" };
    const req = postJson({ first_name: "Ada", email: "ada@example.com" });
    const res = await worker.fetch(req, env);
    const data = await res.json();
    expect(data.ok).toBe(true);
    expect(data.results.task.ok).toBe(true);
    expect(data.results.task.id).toBe("abc123");
    expect(fetch).toHaveBeenCalledWith(
      "https://api.clickup.com/api/v2/list/999/task",
      expect.objectContaining({ method: "POST" })
    );
  });

  it("surfaces a clear error when ClickUp rejects the token", async () => {
    fetch.mockResolvedValueOnce(new Response("unauthorized", { status: 401 }));
    const env = { CLICKUP_TOKEN: "pk_bad", CLICKUP_LIST_ID: "999" };
    const req = postJson({ first_name: "Ada", email: "ada@example.com" });
    const res = await worker.fetch(req, env);
    const data = await res.json();
    expect(data.results.task.ok).toBe(false);
    expect(data.results.task.error).toMatch(/401/);
  });

  it("captures the lead via email even when ClickUp is not configured", async () => {
    fetch.mockResolvedValueOnce(new Response(JSON.stringify({ id: "email-1" }), { status: 200 }));
    const env = { RESEND_API_KEY: "re_x", NOTIFY_TO: "you@example.com" };
    const req = postJson({ first_name: "Ada", email: "ada@example.com" });
    const res = await worker.fetch(req, env);
    const data = await res.json();
    expect(data.ok).toBe(true);
    expect(data.results.email.ok).toBe(true);
    expect(data.results.task.ok).toBe(false); // no ClickUp config
  });

  it("returns 502 with the fallback message when nothing is configured", async () => {
    const req = postJson({ first_name: "Ada", email: "ada@example.com" });
    const res = await worker.fetch(req, { FALLBACK_CONTACT_MESSAGE: "Call us instead." });
    const data = await res.json();
    expect(res.status).toBe(502);
    expect(data.ok).toBe(false);
    expect(data.message).toBe("Call us instead.");
  });
});
