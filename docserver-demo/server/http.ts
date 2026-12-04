import { Effect, Option } from "effect";
import { HttpRouter, HttpServerRequest, HttpServerResponse } from "effect/http";
import { Auth } from "./auth.ts";
import { type DocserverError, HttpError, unauthorized } from "./errors.ts";

export const json = (body: unknown, status = 200, headers: Record<string, string> = {}) =>
  HttpServerResponse.jsonUnsafe(body, { status, headers: { "cache-control": "no-store", ...headers } });

const errorJson = (message: string, status: number) => json({ error: message }, status);

/** Turns the app's refusals into `{ error }` responses; anything else stays a defect. */
export const answer = <R>(
  effect: Effect.Effect<HttpServerResponse.HttpServerResponse, HttpError | DocserverError, R>,
) =>
  effect.pipe(
    Effect.catchTags({
      HttpError: (error) => Effect.succeed(errorJson(error.message, error.status)),
      DocserverError: (error) =>
        Effect.succeed(errorJson(error.message, error.status >= 400 && error.status < 600 ? error.status : 502)),
    }),
    Effect.catchDefect((defect) =>
      Effect.logError("request failed", defect).pipe(Effect.as(errorJson("internal error", 500))),
    ),
  );

export const request = HttpServerRequest.HttpServerRequest;

export const url = Effect.map(request, (req) => new URL(req.url, "http://local"));

export const param = (name: string) =>
  Effect.map(HttpRouter.params, (params) => params[name] ?? "");

export const body = Effect.gen(function* () {
  const req = yield* request;
  const parsed = yield* req.json.pipe(Effect.orElseSucceed(() => null));
  return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? (parsed as Record<string, unknown>) : {};
});

export const bytes = Effect.gen(function* () {
  const req = yield* request;
  const buffer = yield* req.arrayBuffer.pipe(Effect.mapError(() => new HttpError({ status: 400, message: "no body" })));
  return new Uint8Array(buffer);
});

export const signedIn = Effect.gen(function* () {
  const auth = yield* Auth;
  const who = Option.getOrNull(yield* auth.principal(yield* request));
  return who ?? (yield* Effect.fail(unauthorized()));
});
