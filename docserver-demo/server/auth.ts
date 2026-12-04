import { Context, Duration, Effect, Layer, Option } from "effect";
import { Headers, HttpRouter, HttpServerRequest, HttpServerResponse } from "effect/http";
import { createHmac, randomBytes, timingSafeEqual } from "node:crypto";
import { defaultName } from "../shared/names.ts";
import { AppConfig } from "./config.ts";
import { Files, type Principal } from "./files.ts";

const COOKIE = "office_id";
const COOKIE_TTL = Duration.days(400);

/** Anyone who opens the app gets an id in a signed cookie; there is no sign-in. */
const make = Effect.gen(function* () {
  const config = yield* AppConfig;
  const files = yield* Files;
  const secret = config.sessionSecret;

  const sign = (id: string) => createHmac("sha256", secret).update("cookie:" + id).digest("base64url").slice(0, 22);

  const idOf = (value: string | undefined): string | null => {
    const dot = value?.lastIndexOf(".") ?? -1;
    if (!value || dot < 1) return null;
    const id = value.slice(0, dot);
    const given = Buffer.from(value.slice(dot + 1));
    const want = Buffer.from(sign(id));
    return given.length === want.length && timingSafeEqual(given, want) ? id : null;
  };

  const person = (id: string) =>
    Effect.map(files.personName(id), (name): Principal => ({ id, name: name ?? defaultName(id) }));

  const principal = (request: HttpServerRequest.HttpServerRequest) => {
    const id = idOf(request.cookies[COOKIE]);
    return id ? Effect.map(person(id), Option.some) : Effect.succeed(Option.none<Principal>());
  };

  /** Gives a request without a valid cookie a new id, as if it had sent one, and sets it on the way out. */
  const identify = <E, R>(app: Effect.Effect<HttpServerResponse.HttpServerResponse, E, R>) =>
    Effect.gen(function* () {
      const req = yield* HttpServerRequest.HttpServerRequest;
      if (idOf(req.cookies[COOKIE])) return yield* app;
      const id = "u" + randomBytes(12).toString("hex");
      const value = id + "." + sign(id);
      const cookie = [req.headers.cookie, COOKIE + "=" + value].filter(Boolean).join("; ");
      const seen = req.modify({ headers: Headers.set(req.headers, "cookie", cookie) });
      const res = yield* Effect.provideService(app, HttpServerRequest.HttpServerRequest, seen);
      return HttpServerResponse.setCookieUnsafe(res, COOKIE, value, {
        path: "/",
        maxAge: COOKIE_TTL,
        httpOnly: true,
        secure: config.appUrl.startsWith("https:"),
        sameSite: "lax",
      });
    });

  return { principal, identify };
});

export class Auth extends Context.Service<Auth, Effect.Success<typeof make>>()("office/Auth") {
  static readonly layer = Layer.effect(Auth, make);
}

export const IdentityMiddleware = HttpRouter.middleware(
  Effect.map(Effect.service(Auth), (auth) => auth.identify),
  { global: true },
);
