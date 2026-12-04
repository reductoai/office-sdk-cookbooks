/**
 * Cloudflare Worker: serves the static build from dist/ and gates /reducto behind a Turnstile-backed,
 * IP-bound HMAC session cookie, same-origin checks, per-IP rate limits, and a 64 KB body cap.
 * Secrets (wrangler secret put): REDUCTO_API_KEY, TURNSTILE_SITE_KEY, TURNSTILE_SECRET_KEY.
 */
import { licenseProxy } from "@reductoai/xlsx/license-proxy";

interface RateLimit {
  limit(options: { key: string }): Promise<{ success: boolean }>;
}

interface Env {
  REDUCTO_API_KEY?: string;
  TURNSTILE_SITE_KEY?: string;
  TURNSTILE_SECRET_KEY?: string;
  SESSION_LIMITER?: RateLimit;
  LICENSE_LIMITER?: RateLimit;
  ASSETS: { fetch(request: Request): Promise<Response> };
}

const COOKIE_NAME = "reducto_demo_session";
const SESSION_TTL_SEC = 2 * 60 * 60;
const MAX_BODY_BYTES = 64 * 1024;
const TURNSTILE_VERIFY_URL = "https://challenges.cloudflare.com/turnstile/v0/siteverify";
const encoder = new TextEncoder();

let proxy: ((request: Request) => Promise<Response>) | undefined;

function json(data: unknown, status = 200, extraHeaders?: HeadersInit): Response {
  const headers = new Headers(extraHeaders);
  headers.set("content-type", "application/json");
  headers.set("cache-control", "no-store");
  return new Response(JSON.stringify(data), { status, headers });
}

function clientIp(request: Request): string {
  return request.headers.get("cf-connecting-ip") ?? "unknown";
}

function isSameOrigin(request: Request, url: URL): boolean {
  const origin = request.headers.get("origin");
  const fetchSite = request.headers.get("sec-fetch-site");
  return origin === url.origin && fetchSite === "same-origin";
}

function toHex(bytes: Uint8Array): string {
  return Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
}

function fromHex(hex: string): Uint8Array | null {
  if (hex.length % 2 !== 0 || !/^[0-9a-f]+$/i.test(hex)) return null;
  const out = new Uint8Array(hex.length / 2);
  for (let i = 0; i < out.length; i++) out[i] = parseInt(hex.slice(i * 2, i * 2 + 2), 16);
  return out;
}

function signingSecret(env: Env): string | null {
  return env.TURNSTILE_SECRET_KEY || env.REDUCTO_API_KEY || null;
}

async function hmacKey(secret: string): Promise<CryptoKey> {
  return crypto.subtle.importKey(
    "raw",
    encoder.encode(secret),
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign", "verify"],
  );
}

async function ipTag(ip: string, secret: string): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", encoder.encode(`${ip}:${secret}`));
  return toHex(new Uint8Array(digest)).slice(0, 16);
}

async function mintSessionCookie(ip: string, secret: string, secure: boolean): Promise<{ cookie: string; expiresAt: number }> {
  const exp = Math.floor(Date.now() / 1000) + SESSION_TTL_SEC;
  const payload = `${exp}.${await ipTag(ip, secret)}`;
  const sig = new Uint8Array(await crypto.subtle.sign("HMAC", await hmacKey(secret), encoder.encode(payload)));
  const parts = [
    `${COOKIE_NAME}=${payload}.${toHex(sig)}`,
    "Path=/",
    "HttpOnly",
    "SameSite=Strict",
    `Max-Age=${SESSION_TTL_SEC}`,
  ];
  if (secure) parts.push("Secure");
  return { cookie: parts.join("; "), expiresAt: exp * 1000 };
}

function readCookie(request: Request, name: string): string | null {
  const header = request.headers.get("cookie");
  if (!header) return null;
  for (const part of header.split(";")) {
    const eq = part.indexOf("=");
    if (eq > 0 && part.slice(0, eq).trim() === name) return part.slice(eq + 1).trim();
  }
  return null;
}

async function hasValidSession(request: Request, env: Env): Promise<boolean> {
  const secret = signingSecret(env);
  if (!secret) return false;
  const raw = readCookie(request, COOKIE_NAME);
  if (!raw) return false;
  const parts = raw.split(".");
  if (parts.length !== 3) return false;
  const [expStr, tag, sigHex] = parts as [string, string, string];
  const exp = Number(expStr);
  if (!Number.isInteger(exp) || exp <= Math.floor(Date.now() / 1000)) return false;
  const sig = fromHex(sigHex);
  if (!sig) return false;
  if (tag !== (await ipTag(clientIp(request), secret))) return false;
  return crypto.subtle.verify("HMAC", await hmacKey(secret), sig, encoder.encode(`${expStr}.${tag}`));
}

async function verifyTurnstile(token: string, ip: string, hostname: string, secret: string): Promise<boolean> {
  const res = await fetch(TURNSTILE_VERIFY_URL, {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({ secret, response: token, remoteip: ip }),
  });
  if (!res.ok) return false;
  const outcome = (await res.json().catch(() => null)) as { success?: boolean; hostname?: string } | null;
  return outcome?.success === true && outcome.hostname === hostname;
}

async function handleSession(request: Request, env: Env, url: URL): Promise<Response> {
  if (request.method === "GET") {
    return json({
      turnstileSiteKey: env.TURNSTILE_SITE_KEY ?? null,
      authenticated: await hasValidSession(request, env),
    });
  }
  if (request.method !== "POST") return new Response("Method Not Allowed", { status: 405 });
  if (!isSameOrigin(request, url)) return json({ error: "forbidden" }, 403);
  const ip = clientIp(request);
  if (env.SESSION_LIMITER) {
    const { success } = await env.SESSION_LIMITER.limit({ key: `session:${ip}` });
    if (!success) return json({ error: "rate limited" }, 429);
  }
  const secret = signingSecret(env);
  if (!secret) return json({ error: "unconfigured" }, 503);
  if (env.TURNSTILE_SECRET_KEY) {
    const body = (await request.json().catch(() => null)) as { token?: unknown } | null;
    if (typeof body?.token !== "string" || !body.token) return json({ error: "missing token" }, 400);
    const ok = await verifyTurnstile(body.token, ip, url.hostname, env.TURNSTILE_SECRET_KEY);
    if (!ok) return json({ error: "verification failed" }, 403);
  }
  const { cookie, expiresAt } = await mintSessionCookie(ip, secret, url.protocol === "https:");
  return json({ ok: true, expiresAt }, 200, { "set-cookie": cookie });
}

async function handleProxy(request: Request, env: Env, url: URL): Promise<Response> {
  if (request.method !== "POST") return new Response("Method Not Allowed", { status: 405 });
  if (!isSameOrigin(request, url)) return json({ error: "forbidden" }, 403);
  const ip = clientIp(request);
  if (env.LICENSE_LIMITER) {
    const { success } = await env.LICENSE_LIMITER.limit({ key: `license:${ip}` });
    if (!success) return json({ error: "rate limited" }, 429);
  }
  if (env.TURNSTILE_SECRET_KEY && !(await hasValidSession(request, env))) {
    return json({ error: "session required" }, 403);
  }
  const declared = Number(request.headers.get("content-length") ?? "0");
  if (Number.isFinite(declared) && declared > MAX_BODY_BYTES) {
    return json({ error: "payload too large" }, 413);
  }
  const body = await request.arrayBuffer();
  if (body.byteLength > MAX_BODY_BYTES) return json({ error: "payload too large" }, 413);
  proxy ??= licenseProxy({ apiKey: env.REDUCTO_API_KEY });
  return proxy(
    new Request(request.url, {
      method: "POST",
      headers: { "content-type": request.headers.get("content-type") ?? "text/plain" },
      body,
    }),
  );
}

export default {
  async fetch(request: Request, env: Env): Promise<Response> {
    const url = new URL(request.url);
    if (url.pathname === "/reducto-session") return handleSession(request, env, url);
    if (url.pathname === "/reducto" || url.pathname.startsWith("/reducto/")) {
      return handleProxy(request, env, url);
    }
    return env.ASSETS.fetch(request);
  },
};
