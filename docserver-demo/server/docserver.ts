import { Context, Effect, Layer, Stream } from "effect";
import { importPKCS8, SignJWT } from "jose";
import type { FileKind } from "../shared/protocol.ts";
import { AppConfig } from "./config.ts";
import { DocserverError } from "./errors.ts";

export type Scope = "read" | "write" | "admin" | "assets";

/** An op as the docserver logs it. */
export type DocOp = {
  seq: number;
  type: "edit" | "exec" | "replace";
  author: string;
  client?: string;
  at: number;
  change: unknown;
  clientOpId?: string;
  code?: string;
  intent?: string;
  result?: unknown;
  logs?: string[];
};

export type ExecAnswer = {
  ok: boolean;
  status: number;
  seq?: number;
  result?: unknown;
  logs?: string[];
  renders?: { page: number; png: string }[];
  op?: DocOp;
  error?: string;
  fault?: string;
};

/** What an event stream carries; the watcher reads `hello` and `op`. */
export type LiveMessage =
  | { type: "hello"; seq: number; ops?: DocOp[]; behind?: true }
  | { type: "op"; op: DocOp }
  | { type: string; [key: string]: unknown };

const TOKEN_TTL_S = 15 * 60;

const make = Effect.gen(function* () {
  const config = yield* AppConfig;
  const key = yield* Effect.promise(() => importPKCS8(config.docserverPrivateKey, "ES256"));
  const base = config.docserverUrl;

  const token = (claims: { doc?: string; scope: Scope; name?: string }, ttl = TOKEN_TTL_S) =>
    Effect.promise(() =>
      new SignJWT({ ...claims })
        .setProtectedHeader({ alg: "ES256", typ: "JWT" })
        .setIssuedAt()
        .setExpirationTime(Math.floor(Date.now() / 1000) + ttl)
        .sign(key),
    );

  const call = Effect.fn("Docserver.call")(function* (
    path: string,
    init: RequestInit & { as?: string | undefined } = {},
  ) {
    const { as, ...rest } = init;
    const bearer = yield* token({ scope: "admin", ...(as ? { name: as } : {}) });
    const headers = new Headers(rest.headers);
    headers.set("authorization", `Bearer ${bearer}`);
    return yield* Effect.tryPromise({
      try: (signal) => fetch(`${base}${path}`, { ...rest, headers, signal }),
      catch: (cause) => new DocserverError({ status: 502, message: `docserver unreachable: ${String(cause)}` }),
    });
  });

  const failure = (res: Response) =>
    Effect.promise(() => res.text()).pipe(
      Effect.flatMap((text) => {
        let message = text.slice(0, 500) || res.statusText;
        try {
          message = (JSON.parse(text) as { error?: string }).error ?? message;
        } catch {}
        return Effect.fail(new DocserverError({ status: res.status, message }));
      }),
    );

  const ok = (res: Response) => (res.ok ? Effect.succeed(res) : failure(res));
  const json = <A>(res: Response) => Effect.promise(() => res.json() as Promise<A>);
  const bytesOf = (res: Response) => Effect.promise(async () => new Uint8Array(await res.arrayBuffer()));
  const doc = (id: string) => `/docs/${encodeURIComponent(id)}`;

  const create = Effect.fn("Docserver.create")(function* (
    id: string,
    kind: FileKind,
    name: string,
    bytes?: Uint8Array,
    as?: string,
  ) {
    const res = bytes
      ? yield* call(`${doc(id)}?name=${encodeURIComponent(name)}&kind=${kind}`, {
          method: "PUT",
          headers: { "content-type": "application/octet-stream" },
          body: bytes as Uint8Array<ArrayBuffer>,
          as,
        })
      : yield* call(doc(id), {
          method: "PUT",
          headers: { "content-type": "application/json" },
          body: JSON.stringify({ name, kind }),
          as,
        });
    return yield* json<{ seq: number }>(yield* ok(res));
  });

  const content = Effect.fn("Docserver.content")(function* (id: string) {
    const res = yield* ok(yield* call(`${doc(id)}/content`));
    const seq = Number(res.headers.get("x-doc-seq") ?? res.headers.get("etag")?.replace(/"/g, "") ?? 0);
    return { bytes: yield* bytesOf(res), seq };
  });

  const replace = Effect.fn("Docserver.replace")(function* (id: string, bytes: Uint8Array, as: string) {
    const res = yield* ok(
      yield* call(`${doc(id)}/content`, {
        method: "PUT",
        headers: { "content-type": "application/octet-stream" },
        body: bytes as Uint8Array<ArrayBuffer>,
        as,
      }),
    );
    const body = (yield* json<{ seq?: number; op?: DocOp }>(res)) ?? {};
    return body.seq ?? body.op?.seq ?? 0;
  });

  const exec = Effect.fn("Docserver.exec")(function* (
    id: string,
    input: { code: string; intent?: string | undefined; author: string; clientOpId?: string | undefined },
  ) {
    const res = yield* call(`${doc(id)}/exec`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(input),
      as: input.author,
    });
    const body = yield* Effect.promise(() => res.json().catch(() => ({}) as Record<string, unknown>));
    return { ok: res.ok, status: res.status, ...(body as object) } as ExecAnswer;
  });

  const ops = Effect.fn("Docserver.ops")(function* (id: string, since: number) {
    const res = yield* ok(yield* call(`${doc(id)}/ops?since=${since}`));
    return yield* json<{ seq: number; ops: DocOp[] }>(res);
  });

  const page = Effect.fn("Docserver.page")(function* (id: string, n: number, scale: number) {
    const res = yield* ok(yield* call(`${doc(id)}/pages/${n}.png?scale=${scale}`));
    return yield* bytesOf(res);
  });

  const warm = (id: string) => call(`${doc(id)}/warm`, { method: "POST" }).pipe(Effect.ignore);

  const remove = (id: string) => call(doc(id), { method: "DELETE" }).pipe(Effect.ignore);

  const putAsset = Effect.fn("Docserver.putAsset")(function* (id: string, name: string, bytes: Uint8Array) {
    const res = yield* ok(
      yield* call(`${doc(id)}/assets/${encodeURIComponent(name)}`, {
        method: "PUT",
        headers: { "content-type": "application/octet-stream" },
        body: bytes as Uint8Array<ArrayBuffer>,
      }),
    );
    return yield* json<unknown>(res);
  });

  /** The document's server-sent events from `since`: a `hello`, then each op as it lands. */
  const events = (id: string, since: number): Stream.Stream<LiveMessage, DocserverError> =>
    Stream.unwrap(
      Effect.gen(function* () {
        const res = yield* ok(
          yield* call(`${doc(id)}/live?since=${since}`, { headers: { accept: "text/event-stream" } }),
        );
        const body = res.body;
        if (!body) return Stream.empty;
        return Stream.fromReadableStream({
          evaluate: () => body,
          onError: (cause) => new DocserverError({ status: 502, message: String(cause) }),
        }).pipe(
          Stream.decodeText,
          Stream.splitLines,
          Stream.filter((line) => line.startsWith("data:")),
          Stream.map((line) => JSON.parse(line.slice(5).trim()) as LiveMessage),
        );
      }),
    );

  /** A token the live bridge uses on one document. */
  const docToken = (id: string, scope: "read" | "write", name: string) =>
    token({ doc: id, scope, name });

  return {
    docToken,
    create,
    content,
    replace,
    exec,
    ops,
    page,
    warm,
    remove,
    putAsset,
    events,
  };
});

export class Docserver extends Context.Service<Docserver, Effect.Success<typeof make>>()("office/Docserver") {
  static readonly layer = Layer.effect(Docserver, make);
}
