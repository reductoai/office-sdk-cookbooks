import { Context, Duration, Effect, FiberMap, Layer, Option, Ref, Schedule, Semaphore, Stream } from "effect";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import type { LiveEvent, VersionKind } from "../shared/protocol.ts";
import { AppConfig } from "./config.ts";
import { type DocOp, Docserver, type ExecAnswer } from "./docserver.ts";
import { Files } from "./files.ts";
import { Hub } from "./hub.ts";

/** A writer's changes less than this apart fold into one version. */
const BURST_MS = 5 * 60 * 1000;
/** A watcher stops this long after the last op or tab. */
const IDLE_MS = 10 * 60 * 1000;
/** Quiet time before the current version's bytes are stored. */
const SETTLE_MS = 1500;
const THUMB_SCALE = 0.5;

const FOLDS: ReadonlySet<VersionKind> = new Set(["edit", "exec"]);

/**
 * A document's watcher. `following` reads ops until `lastSeen` is `IDLE_MS` old; `closing` stores the
 * last bytes, and `rewatch` asks it to follow again when a tab or an exec came in meanwhile.
 */
type Watch = { run: number } & ({ phase: "following"; lastSeen: number } | { phase: "closing"; rewatch: boolean });

/** Whether the stored bytes trail the live document: `behind` stores at once, `dirty` after `SETTLE_MS` of quiet. */
type Dirty = { kind: "clean" } | { kind: "dirty"; since: number } | { kind: "behind" };

const CLEAN: Dirty = { kind: "clean" };

const make = Effect.gen(function* () {
  const config = yield* AppConfig;
  const files = yield* Files;
  const docserver = yield* Docserver;
  const hub = yield* Hub;
  const watchers = yield* FiberMap.make<string>();
  const watches = new Map<string, Watch>();
  let runs = 0;

  const touch = (id: string) => {
    const watch = watches.get(id);
    if (watch?.phase === "following") watch.lastSeen = Date.now();
  };
  const snapshotDir = join(config.dataDir, "snapshots");
  const thumbDir = join(config.dataDir, "thumbs");
  const renderDir = join(config.dataDir, "renders");

  const render = (id: string, name: string) =>
    /^[\w.-]+\.png$/.test(name)
      ? Effect.tryPromise(() => readFile(join(renderDir, id, name))).pipe(
          Effect.map((buffer) => new Uint8Array(buffer)),
          Effect.option,
        )
      : Effect.succeed(Option.none<Uint8Array>());

  const snapshotPath = (id: string, version: number) => join(snapshotDir, id, `${version}.bin`);
  const thumbPath = (id: string) => join(thumbDir, `${id}.png`);

  const writeSnapshot = Effect.fn("History.writeSnapshot")(function* (id: string, version: number, bytes: Uint8Array) {
    yield* Effect.promise(async () => {
      await mkdir(join(snapshotDir, id), { recursive: true });
      await writeFile(snapshotPath(id, version), bytes);
    });
  });

  const snapshot = (id: string, version: number) =>
    Effect.tryPromise(() => readFile(snapshotPath(id, version))).pipe(
      Effect.map((buffer) => new Uint8Array(buffer)),
      Effect.option,
    );

  const thumbMarkPath = (id: string) => join(thumbDir, `${id}.seq`);

  /** The seq the stored thumbnail shows and whether a tab drew it. */
  const thumbMark = (id: string) =>
    Effect.promise(() =>
      readFile(thumbMarkPath(id), "utf8").then(
        (text) => {
          const [seq, by] = text.split(" ");
          return { seq: Number(seq) || 0, tab: by === "tab" };
        },
        () => ({ seq: -1, tab: false }),
      ),
    );

  /** A tab's drawing wins over the server's at the same seq: it shows the grid as the editor does. */
  const storeThumb = Effect.fn("History.storeThumb")(function* (id: string, png: Uint8Array, seq: number, tab: boolean) {
    const mark = yield* thumbMark(id);
    if (seq < mark.seq || (seq === mark.seq && mark.tab && !tab)) return false;
    yield* Effect.promise(async () => {
      await mkdir(thumbDir, { recursive: true });
      await writeFile(thumbPath(id), png);
      await writeFile(thumbMarkPath(id), `${seq} ${tab ? "tab" : "server"}`);
    });
    return true;
  });

  const drawThumb = (id: string) =>
    Effect.gen(function* () {
      const seq = yield* files.lastSeq(id);
      const png = yield* docserver.page(id, 1, THUMB_SCALE);
      yield* storeThumb(id, png, seq, false);
    }).pipe(Effect.ignore);

  /** The thumbnail a tab drew of its copy at `seq`. */
  const putThumb = (id: string, png: Uint8Array, seq: number) => storeThumb(id, png, seq, true);

  const thumb = (id: string) =>
    Effect.tryPromise(() => readFile(thumbPath(id))).pipe(
      Effect.map((buffer) => new Uint8Array(buffer)),
      Effect.catchCause(() =>
        drawThumb(id).pipe(
          Effect.andThen(Effect.tryPromise(() => readFile(thumbPath(id)))),
          Effect.map((buffer) => new Uint8Array(buffer)),
        ),
      ),
      Effect.option,
    );

  /** Stores the live bytes as the newest version's, and redraws the thumbnail. */
  const settle = Effect.fn("History.settle")(function* (id: string) {
    const last = yield* files.lastVersion(id);
    if (!last) return;
    const { bytes, seq } = yield* docserver.content(id);
    yield* writeSnapshot(id, last.version, bytes);
    yield* files.putVersion(id, { ...last, seq: Math.max(seq, last.seq), bytes: bytes.length });
    yield* files.touch(id, bytes.length, last.at);
    yield* hub.publish(id, { type: "version", version: last.version, author: last.author });
    yield* drawThumb(id);
    yield* hub.publish(id, { type: "settled", seq });
  });

  /** Starts a version (or extends the newest) for one op a tab or an agent made. */
  const record = Effect.fn("History.record")(function* (id: string, op: DocOp) {
    yield* files.setLastSeq(id, op.seq);
    if (op.type === "replace") return false;
    const kind: VersionKind = op.type === "exec" ? "exec" : "edit";
    const last = yield* files.lastVersion(id);
    let changed = false;
    let version = last?.version ?? 0;
    if (!last || last.seq < op.seq) {
      changed = true;
      const folds =
        last && FOLDS.has(last.kind) && last.kind === kind && last.author === op.author && op.at - last.at < BURST_MS;
      if (last && folds) {
        yield* files.putVersion(id, { ...last, seq: op.seq, at: op.at, edits: last.edits + 1 });
      } else {
        version += 1;
        yield* files.putVersion(id, { version, seq: op.seq, author: op.author, kind, since: op.at, at: op.at, edits: 1, bytes: 0 });
        yield* files.touch(id, null, op.at);
        yield* hub.publish(id, { type: "version", version, author: op.author });
      }
    }
    if (op.type === "exec") {
      const event: LiveEvent = {
        type: "exec",
        seq: op.seq,
        at: op.at,
        author: op.author,
        version,
        ...(op.intent ? { intent: op.intent } : {}),
        code: op.code ?? "",
        result: resultText(op.result, op.logs),
        ok: true,
        documentChanged: true,
        renders: [],
        ms: 0,
      };
      yield* files.addEvent(id, { seq: op.seq, type: "exec", at: op.at, body: event, op: op.seq });
    }
    return changed;
  });

  /** Follows one document's ops until it has been idle for `IDLE_MS`, then stores what is unsaved. */
  const followOnce = (id: string, run: number) =>
    Effect.gen(function* () {
      const dirty = yield* Ref.make<Dirty>(CLEAN);
      const since = yield* files.lastSeq(id);
      const onOp = (op: DocOp) =>
        record(id, op).pipe(
          Effect.tap((changed) => (changed ? Ref.set(dirty, { kind: "dirty", since: Date.now() }) : Effect.void)),
          Effect.tap(() => Effect.sync(() => touch(id))),
        );
      const consume = docserver.events(id, since).pipe(
        Stream.runForEach((message) => {
          if (message.type === "hello") {
            const hello = message as { ops?: DocOp[]; behind?: true };
            return Effect.forEach(hello.ops ?? [], onOp, { discard: true }).pipe(
              Effect.andThen(hello.behind ? Ref.set(dirty, { kind: "behind" }) : Effect.void),
            );
          }
          if (message.type === "op") return onOp((message as { op: DocOp }).op).pipe(Effect.asVoid);
          return Effect.void;
        }),
        Effect.retry(Schedule.spaced("2 seconds")),
      );
      const flush = Effect.gen(function* () {
        const state = yield* Ref.get(dirty);
        if (state.kind === "clean" || (state.kind === "dirty" && Date.now() - state.since < SETTLE_MS)) return;
        yield* Ref.set(dirty, CLEAN);
        yield* settle(id).pipe(Effect.catchCause(Effect.logWarning));
      }).pipe(Effect.repeat(Schedule.spaced("500 millis")));
      const idle = Effect.gen(function* () {
        while (true) {
          const watch = watches.get(id);
          if (watch?.phase !== "following" || Date.now() - watch.lastSeen >= IDLE_MS) return;
          yield* Effect.sleep(Duration.seconds(15));
        }
      });
      yield* Effect.raceFirst(Effect.all([consume, flush], { concurrency: "unbounded" }), idle);
      watches.set(id, { run, phase: "closing", rewatch: false });
      if ((yield* Ref.get(dirty)).kind !== "clean") yield* settle(id).pipe(Effect.ignore);
    });

  /** The entry goes only if this run still owns it: a watcher that replaced it keeps its own. */
  const release = (id: string, run: number) => {
    if (watches.get(id)?.run === run) watches.delete(id);
  };

  /** Follows again when asked to while closing; the check and the delete run in one step. */
  const follow = (id: string, run: number) =>
    Effect.gen(function* () {
      while (true) {
        yield* followOnce(id, run);
        const watch = watches.get(id);
        if (watch?.phase !== "closing" || !watch.rewatch) return release(id, run);
        watches.set(id, { run, phase: "following", lastSeen: Date.now() });
      }
    }).pipe(
      Effect.ensuring(Effect.sync(() => release(id, run))),
      Effect.withSpan("History.follow", { attributes: { id } }),
    );

  /** Keeps a document's watcher running for another `IDLE_MS`, or has a closing one follow again. */
  const watch = Effect.fn("History.watch")(function* (id: string) {
    const current = watches.get(id);
    if (current?.phase === "following") return touch(id);
    if (current?.phase === "closing") {
      current.rewatch = true;
      return;
    }
    const run = ++runs;
    watches.set(id, { run, phase: "following", lastSeen: Date.now() });
    yield* FiberMap.run(watchers, id, follow(id, run));
  });

  /**
   * Whole-document writes (first bytes, upload over, revert) run one at a time per file. Each reads
   * the newest version to number its own, and only the first may move an empty file to live.
   */
  const writes = new Map<string, { lock: Semaphore.Semaphore; users: number }>();
  const exclusive = <A, E, R>(id: string, effect: Effect.Effect<A, E, R>) =>
    Effect.acquireUseRelease(
      Effect.sync(() => {
        const entry = writes.get(id) ?? { lock: Semaphore.makeUnsafe(1), users: 0 };
        entry.users++;
        writes.set(id, entry);
        return entry;
      }),
      (entry) => entry.lock.withPermits(1)(effect),
      (entry) =>
        Effect.sync(() => {
          if (--entry.users === 0) writes.delete(id);
        }),
    );

  /** A new document: version 1 holds its first bytes. */
  const started = Effect.fn("History.started")(function* (
    id: string,
    input: { author: string; kind: VersionKind; name: string; seq: number; at?: number },
  ) {
    const at = input.at ?? Date.now();
    const { bytes, seq } = yield* docserver.content(id);
    const last = yield* files.lastVersion(id);
    const version = (last?.version ?? 0) + 1;
    yield* files.putVersion(id, {
      version,
      seq: Math.max(seq, input.seq),
      author: input.author,
      kind: input.kind,
      since: at,
      at,
      edits: 1,
      bytes: bytes.length,
    });
    yield* files.setLastSeq(id, seq);
    yield* writeSnapshot(id, version, bytes);
    yield* files.touch(id, bytes.length, at);
    const event: LiveEvent = {
      type: "upload",
      seq,
      at,
      author: input.author,
      version,
      name: input.name,
      size: bytes.length,
      ...(input.kind === "blank" ? { blank: true } : {}),
    };
    const eventId = yield* files.addEvent(id, { seq, type: "upload", at, body: event });
    yield* hub.publish(id, { type: "event", event: { ...event, seq: eventId ?? seq } });
    // Tabs waiting on an empty file start their live session on this.
    yield* hub.publish(id, { type: "document", version, seq, reason: "upload", author: input.author });
    yield* drawThumb(id).pipe(Effect.forkDetach);
    return version;
  });

  /** New bytes for the whole document: an upload over it, or a stored version brought back. */
  const replaced = Effect.fn("History.replaced")(function* (
    id: string,
    input: { author: string; bytes: Uint8Array; kind: "upload" | "revert"; name: string; to?: number },
  ) {
    yield* settle(id).pipe(Effect.ignore);
    const seq = yield* docserver.replace(id, input.bytes, input.author);
    const at = Date.now();
    const last = yield* files.lastVersion(id);
    const version = (last?.version ?? 0) + 1;
    yield* files.putVersion(id, {
      version,
      seq,
      author: input.author,
      kind: input.kind,
      since: at,
      at,
      edits: 1,
      bytes: input.bytes.length,
    });
    yield* files.setLastSeq(id, seq);
    yield* writeSnapshot(id, version, input.bytes);
    yield* files.touch(id, input.bytes.length, at);
    const event: LiveEvent =
      input.kind === "revert"
        ? { type: "revert", seq, at, author: input.author, version, to: input.to ?? 0 }
        : { type: "upload", seq, at, author: input.author, version, name: input.name, size: input.bytes.length };
    const eventId = yield* files.addEvent(id, { seq, type: input.kind, at, body: event });
    yield* hub.publish(id, { type: "event", event: { ...event, seq: eventId ?? seq } });
    yield* hub.publish(id, {
      type: "document",
      version,
      seq,
      reason: input.kind === "revert" ? "revert" : "upload",
      author: input.author,
    });
    yield* hub.publish(id, { type: "version", version, author: input.author });
    yield* drawThumb(id).pipe(Effect.forkDetach);
    return { version, seq };
  });

  /** An exec this server ran: the event gets its timing and renders, which the op lacks. */
  const executed = Effect.fn("History.executed")(function* (
    id: string,
    input: { author: string; code: string; intent?: string | undefined; answer: ExecAnswer; ms: number },
  ) {
    const { answer } = input;
    const seq = answer.op?.seq ?? answer.seq ?? 0;
    const at = answer.op?.at ?? Date.now();
    const renders = yield* Effect.forEach(answer.renders ?? [], (render, index) =>
      Effect.promise(async () => {
        const name = `${seq}-${at}-${index}-p${render.page}.png`;
        await mkdir(join(renderDir, id), { recursive: true });
        await writeFile(join(renderDir, id, name), Buffer.from(render.png, "base64"));
        return { page: render.page, url: `/f/${id}/renders/${name}` };
      }),
    );
    if (answer.op) yield* record(id, answer.op);
    const version = (yield* files.lastVersion(id))?.version ?? 0;
    const event: LiveEvent = {
      type: "exec",
      seq,
      at,
      author: input.author,
      version,
      ...(input.intent ? { intent: input.intent } : {}),
      code: input.code,
      result: answer.ok ? resultText(answer.result, answer.logs) : (answer.error ?? `failed (${answer.status})`),
      ok: answer.ok,
      documentChanged: Boolean(answer.op),
      renders,
      ms: input.ms,
    };
    const eventId = yield* files.addEvent(id, { seq, type: "exec", at, body: event, op: answer.op?.seq }, true);
    const sent = { ...event, seq: eventId ?? seq };
    yield* hub.publish(id, { type: "event", event: sent });
    return sent;
  });

  return { watch, exclusive, started, replaced, executed, snapshot, thumb, putThumb, render };
});

function resultText(result: unknown, logs: readonly string[] | undefined): string {
  const lines = [...(logs ?? [])];
  if (result !== undefined && result !== null) {
    lines.push(typeof result === "string" ? result : JSON.stringify(result, null, 2));
  }
  return lines.join("\n").slice(0, 20_000);
}

export class History extends Context.Service<History, Effect.Success<typeof make>>()("office/History") {
  static readonly layer = Layer.effect(History, make);
}
