import { Duration, Effect, Queue } from "effect";
import { HttpRouter, HttpServerResponse } from "effect/http";
import * as Socket from "effect/socket/Socket";
import {
  type LiveEvent,
  type LiveInfo,
  type LiveServerMessage,
  SEQ_HEADER,
  SOCKET_PING,
  SOCKET_PING_MS,
  SOCKET_PONG,
} from "../shared/protocol.ts";
import { AppConfig } from "./config.ts";
import { Docserver } from "./docserver.ts";
import { HttpError } from "./errors.ts";
import { reached } from "./file-routes.ts";
import { Files } from "./files.ts";
import { History } from "./history.ts";
import { Hub } from "./hub.ts";
import { answer, bytes, json, request, url } from "./http.ts";

/**
 * Two channels per tab. The editor syncs the document itself (`connectDocserver`) over `/docs/:id/*`,
 * which this app passes through to the docserver as is, with a token from `/f/:id/token`. The app's
 * own news about the file (versions, activity, agent runs, a new document) goes over `/f/:id/ws`.
 */

/** A tab pings every SOCKET_PING_MS; one silent for longer than this is gone, even when its close never arrives. */
const TAB_SILENT_MS = SOCKET_PING_MS * 2.5;

type FileRow = Effect.Success<ReturnType<typeof reached>>["file"];

const liveInfo = Effect.fn("Live.info")(function* (file: FileRow) {
  const files = yield* Files;
  const last = yield* files.lastVersion(file.id);
  return {
    id: file.id,
    name: file.name,
    version: last?.version ?? 0,
    hasDocument: last !== undefined,
    kind: file.kind,
    createdAt: file.createdAt,
  } satisfies LiveInfo;
});

const recentEvents = Effect.fn("Live.events")(function* (id: string) {
  const rows = yield* (yield* Files).events(id);
  return rows.map((row) => ({ ...JSON.parse(row.body), seq: row.id }) as LiveEvent);
});

/** A docserver token for this file and person: read for a viewer, write for an editor. Short-lived; the editor asks again. */
const token = Effect.gen(function* () {
  const { who, file, role } = yield* reached("view");
  yield* (yield* History).watch(file.id);
  const token = yield* (yield* Docserver).docToken(file.id, role === "view" ? "read" : "write", who.name);
  return json({ token });
});

/** The app's news about a file. Hello carries the file as it is now, so the hub's news is only forwarded after it. */
const events = Effect.gen(function* () {
  const { who, file } = yield* reached("view");
  const req = yield* request;
  const history = yield* History;
  const hub = yield* Hub;
  yield* history.watch(file.id);
  const down = yield* req.upgrade.pipe(Effect.mapError(() => new HttpError({ status: 426, message: "a WebSocket upgrade" })));

  yield* Effect.gen(function* () {
    const read = yield* Socket.readerString(down);
    const write = yield* down.writer;
    const outbox = yield* Queue.unbounded<LiveServerMessage>();
    let heardAt = Date.now();
    yield* hub.subscribe(file.id, (message) => Queue.offerUnsafe(outbox, message));
    yield* Queue.offer(outbox, {
      type: "hello",
      info: yield* liveInfo(file),
      events: yield* recentEvents(file.id),
      running: hub.running(file.id),
      name: who.name,
    });

    const fromTab = Effect.gen(function* () {
      while (true) {
        for (const frame of yield* read) {
          heardAt = Date.now();
          if (frame === SOCKET_PING) yield* write.write(SOCKET_PONG);
        }
      }
    });
    const toTab = Effect.gen(function* () {
      while (true) yield* write.write(JSON.stringify(yield* Queue.take(outbox)));
    });
    const watchdog = Effect.gen(function* () {
      while (Date.now() - heardAt < TAB_SILENT_MS) yield* Effect.sleep(Duration.seconds(2));
    });

    yield* Effect.raceAllFirst([fromTab, toTab, watchdog]).pipe(
      Effect.catchCause((cause) => Effect.logDebug("events socket closed", cause)),
    );
    yield* write.write(new Socket.CloseEvent(1000, "bye")).pipe(Effect.ignore);
  }).pipe(Effect.scoped, Effect.catchCause((cause) => Effect.logWarning("events socket failed", cause)));

  return HttpServerResponse.empty();
});

/** Response headers the editor's live client reads from `/content` and `/ops`. */
const PASSED_HEADERS = ["content-type", "content-disposition", "x-doc-seq", "x-doc-session", "x-trace-id"];

/** `GET /docs/:id/content` and `/ops`, as the docserver answers them. The token in the request does the authorising. */
const passGet = (route: "content" | "ops") =>
  Effect.gen(function* () {
    yield* reached("view");
    const req = yield* request;
    const { pathname, search } = yield* url;
    const config = yield* AppConfig;
    const auth = req.headers["authorization"];
    const res = yield* Effect.tryPromise({
      try: (signal) => fetch(config.docserverUrl + pathname + search, { headers: auth ? { authorization: auth } : {}, signal }),
      catch: () => new HttpError({ status: 502, message: `docserver ${route} unavailable` }),
    });
    const headers: Record<string, string> = { "cache-control": "no-store" };
    for (const name of PASSED_HEADERS) {
      const value = res.headers.get(name);
      if (value !== null) headers[name] = value;
    }
    const body = new Uint8Array(yield* Effect.promise(() => res.arrayBuffer()));
    return HttpServerResponse.uint8Array(body, { status: res.status, headers });
  });

/** The live socket, frame for frame both ways, ending with the code the closing side gave (4000 deleted, 4002 reload, ...). */
const passLive = Effect.gen(function* () {
  yield* reached("view");
  const req = yield* request;
  const { pathname, search } = yield* url;
  const config = yield* AppConfig;
  const target = new URL(config.docserverUrl + pathname + search);
  target.protocol = target.protocol === "https:" ? "wss:" : "ws:";
  const down = yield* req.upgrade.pipe(Effect.mapError(() => new HttpError({ status: 426, message: "a WebSocket upgrade" })));

  yield* Effect.gen(function* () {
    const up = yield* Socket.makeWebSocket(target.toString(), { openTimeout: "10 seconds" }).pipe(
      Effect.provide(Socket.layerWebSocketConstructorGlobal),
    );
    const upWrite = yield* up.writer;
    const downWrite = yield* down.writer;
    /** Frames from one side to the other until it closes; resolves to how it closed. */
    const relay = (from: Socket.Socket, to: typeof upWrite) =>
      Effect.gen(function* () {
        const reader = yield* from.reader;
        while (true) yield* to.writeAll(yield* reader.pull);
      }).pipe(
        Effect.catch((error) =>
          Effect.succeed(
            Socket.isSocketError(error) && error.reason._tag === "SocketCloseError"
              ? new Socket.CloseEvent(error.reason.code, error.reason.closeReason)
              : new Socket.CloseEvent(1011, "upstream failed"),
          ),
        ),
      );
    const fromUp = relay(up, downWrite).pipe(Effect.flatMap((close) => downWrite.write(close).pipe(Effect.ignore)));
    const fromTab = relay(down, upWrite).pipe(Effect.flatMap((close) => upWrite.write(closable(close)).pipe(Effect.ignore)));
    yield* Effect.raceFirst(fromUp, fromTab);
  }).pipe(
    Effect.scoped,
    Effect.catchCause((cause) =>
      Effect.logWarning("live pass-through failed", cause).pipe(
        Effect.andThen(Effect.scoped(Effect.flatMap(down.writer, (w) => w.write(new Socket.CloseEvent(1011, "docserver unreachable"))))),
        Effect.ignore,
      ),
    ),
  );

  return HttpServerResponse.empty();
});

/** A browser may only send 1000 or 3000-4999; anything else (1001 going away, 1006 dropped) reaches the docserver as 1000. */
const closable = (close: Socket.CloseEvent) =>
  close.code === 1000 || (close.code >= 3000 && close.code < 5000) ? close : new Socket.CloseEvent(1000, close.reason);

const THUMB_MAX = 2 * 1024 * 1024;

/** The tab's drawing of slide 1 or the sheet's corner, kept unless a newer one is stored. */
const thumb = Effect.gen(function* () {
  const { file } = yield* reached("edit");
  const req = yield* request;
  const seq = Number(req.headers[SEQ_HEADER.toLowerCase()]);
  if (!Number.isSafeInteger(seq) || seq < 0) return yield* Effect.fail(new HttpError({ status: 400, message: "seq header" }));
  const png = yield* bytes;
  if (png.length === 0 || png.length > THUMB_MAX) return yield* Effect.fail(new HttpError({ status: 413, message: "thumbnail size" }));
  const stored = yield* (yield* History).putThumb(file.id, png, seq);
  return HttpServerResponse.empty({ status: stored ? 204 : 409 });
});

export const LiveRoutes = HttpRouter.addAll([
  HttpRouter.route("GET", "/f/:id/ws", answer(events)),
  HttpRouter.route("GET", "/f/:id/token", answer(token)),
  HttpRouter.route("PUT", "/f/:id/thumb", answer(thumb)),
  HttpRouter.route("GET", "/docs/:id/content", answer(passGet("content"))),
  HttpRouter.route("GET", "/docs/:id/ops", answer(passGet("ops"))),
  HttpRouter.route("GET", "/docs/:id/live", answer(passLive)),
]);
