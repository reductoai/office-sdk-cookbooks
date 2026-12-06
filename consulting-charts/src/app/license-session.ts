interface TurnstileApi {
  render(
    container: HTMLElement,
    options: {
      sitekey: string;
      callback: (token: string) => void;
      "error-callback"?: () => void;
      "expired-callback"?: () => void;
    },
  ): string;
  remove(widgetId: string): void;
}

declare global {
  interface Window {
    turnstile?: TurnstileApi;
  }
}

const SESSION_URL = "/reducto-session";
const TURNSTILE_SCRIPT = "https://challenges.cloudflare.com/turnstile/v0/api.js?render=explicit";
const RENEW_MS = 90 * 60_000;
const TIMEOUT_MS = 15_000;

let scriptPromise: Promise<TurnstileApi> | null = null;
let renewTimer: ReturnType<typeof setInterval> | null = null;

function loadTurnstile(): Promise<TurnstileApi> {
  if (window.turnstile) return Promise.resolve(window.turnstile);
  if (scriptPromise) return scriptPromise;
  scriptPromise = new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = TURNSTILE_SCRIPT;
    script.async = true;
    script.defer = true;
    script.onload = () =>
      window.turnstile ? resolve(window.turnstile) : reject(new Error("Turnstile unavailable"));
    script.onerror = () => reject(new Error("Failed to load Turnstile"));
    document.head.appendChild(script);
  });
  return scriptPromise;
}

async function solveTurnstile(sitekey: string): Promise<string> {
  const api = await loadTurnstile();
  const host = document.createElement("div");
  host.style.cssText = "position:fixed;width:0;height:0;overflow:hidden;pointer-events:none;";
  document.body.appendChild(host);
  return new Promise<string>((resolve, reject) => {
    let widgetId: string | null = null;
    const cleanup = () => {
      clearTimeout(timer);
      if (widgetId) {
        try {
          api.remove(widgetId);
        } catch {}
      }
      host.remove();
    };
    const timer = setTimeout(() => {
      cleanup();
      reject(new Error("Turnstile timed out"));
    }, TIMEOUT_MS);
    widgetId = api.render(host, {
      sitekey,
      callback: (token) => {
        cleanup();
        resolve(token);
      },
      "error-callback": () => {
        cleanup();
        reject(new Error("Turnstile failed"));
      },
      "expired-callback": () => {
        cleanup();
        reject(new Error("Turnstile expired"));
      },
    });
  });
}

async function mintSession(sitekey: string): Promise<void> {
  const token = await solveTurnstile(sitekey);
  await fetch(SESSION_URL, {
    method: "POST",
    credentials: "same-origin",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({ token }),
  });
}

function scheduleRenewal(sitekey: string): void {
  if (renewTimer) return;
  renewTimer = setInterval(() => {
    void mintSession(sitekey).catch(() => {});
  }, RENEW_MS);
}

/** Obtains the Worker's Turnstile-backed session cookie before editors call `/reducto`. No-op in dev. */
export async function ensureLicenseSession(): Promise<void> {
  try {
    const res = await fetch(SESSION_URL, { credentials: "same-origin", cache: "no-store" });
    if (!res.ok) return;
    const contentType = res.headers.get("content-type") ?? "";
    if (!contentType.includes("application/json")) return;
    const state = (await res.json()) as { turnstileSiteKey?: string | null; authenticated?: boolean };
    if (!state.turnstileSiteKey) return;
    scheduleRenewal(state.turnstileSiteKey);
    if (state.authenticated) return;
    await mintSession(state.turnstileSiteKey);
  } catch {
    // Allow app mount even if verification fails; the editor surfaces any license error.
  }
}
