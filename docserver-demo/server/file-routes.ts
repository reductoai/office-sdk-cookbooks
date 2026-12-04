import { Effect, Option } from "effect";
import { HttpRouter, HttpServerResponse } from "effect/http";
import {
  type FileRole,
  KIND_FORMAT,
  type LiveEvent,
  type LiveVersion,
  SEQ_HEADER,
  VERSION_HEADER,
  writerName,
  exportsPdf,
} from "../shared/protocol.ts";
import { Docserver } from "./docserver.ts";
import { badRequest, notFound } from "./errors.ts";
import { Files } from "./files.ts";
import { History } from "./history.ts";
import { answer, body, bytes, json, param, signedIn, url } from "./http.ts";
import { kindFileName, Ops } from "./ops.ts";
import { Pdf } from "./pdf.ts";

export const reached = (need: FileRole) =>
  Effect.gen(function* () {
    const who = yield* signedIn;
    const { file, role } = yield* (yield* Ops).reach(yield* param("id"), who, need);
    return { who, file, role };
  });

const download = (bytes: Uint8Array, name: string, kind: keyof typeof KIND_FORMAT, headers: Record<string, string>) =>
  HttpServerResponse.uint8Array(bytes, {
    contentType: KIND_FORMAT[kind].type,
    headers: {
      "content-disposition": `attachment; filename="${kindFileName(name, kind).replaceAll('"', "")}"; filename*=UTF-8''${encodeURIComponent(kindFileName(name, kind))}`,
      "cache-control": "no-store",
      "access-control-expose-headers": `${SEQ_HEADER}, ${VERSION_HEADER}, content-disposition`,
      ...headers,
    },
  });

const document = Effect.gen(function* () {
  const { file } = yield* reached("view");
  const files = yield* Files;
  const history = yield* History;
  const docserver = yield* Docserver;
  const { searchParams } = yield* url;
  const asked = searchParams.get("version");
  if (asked !== null) {
    const row = yield* files.version(file.id, Number(asked));
    const stored = row ? yield* history.snapshot(file.id, row.version) : Option.none();
    if (!row || Option.isNone(stored)) return yield* Effect.fail(notFound("no such version"));
    return download(stored.value, file.name, file.kind, {
      [SEQ_HEADER]: String(row.seq),
      [VERSION_HEADER]: String(row.version),
    });
  }
  const last = yield* files.lastVersion(file.id);
  if (!last) return yield* Effect.fail(notFound("the file has no document yet"));
  const { bytes, seq } = yield* docserver.content(file.id);
  return download(bytes, file.name, file.kind, { [SEQ_HEADER]: String(seq), [VERSION_HEADER]: String(last.version) });
});

const upload = Effect.gen(function* () {
  const { who, file } = yield* reached("edit");
  const { searchParams } = yield* url;
  yield* (yield* Ops).upload(file, yield* bytes, who.name, searchParams.get("name"));
  return json({ ok: true });
});

const versions = Effect.gen(function* () {
  const { file } = yield* reached("view");
  const rows = yield* (yield* Files).versions(file.id);
  return json(
    rows.map(
      (row): LiveVersion => ({
        version: row.version,
        author: row.author,
        at: row.at,
        kind: row.kind,
        since: row.since,
        edits: row.edits,
      }),
    ),
  );
});

const revert = Effect.gen(function* () {
  const { who, file } = yield* reached("edit");
  const files = yield* Files;
  const history = yield* History;
  const input = yield* body;
  const to = Number(input.version);
  const row = Number.isInteger(to) ? yield* files.version(file.id, to) : undefined;
  const stored = row ? yield* history.snapshot(file.id, row.version) : Option.none();
  if (!row || Option.isNone(stored)) return yield* Effect.fail(badRequest("no such version"));
  const author = writerName(input.agent) ?? who.name;
  const done = yield* history.exclusive(
    file.id,
    history.replaced(file.id, { author, bytes: stored.value, kind: "revert", name: file.name, to }),
  );
  return json(done);
});

const activity = Effect.gen(function* () {
  const { file } = yield* reached("view");
  const rows = yield* (yield* Files).events(file.id);
  return json({ events: rows.map((row) => ({ ...JSON.parse(row.body), seq: row.id }) as LiveEvent) });
});

const exec = Effect.gen(function* () {
  const { who, file } = yield* reached("edit");
  const ops = yield* Ops;
  const input = yield* body;
  if (typeof input.code !== "string" || !input.code.trim()) return yield* Effect.fail(badRequest("code: the JavaScript to run"));
  const agent = writerName(input.agent) ?? who.name;
  const intent = typeof input.intent === "string" ? input.intent.slice(0, 200) : undefined;
  const { answer: done, ms, renders } = yield* ops.exec(file, { code: input.code, intent, author: agent });
  return json(
    {
      ok: done.ok,
      seq: done.op?.seq ?? done.seq,
      result: done.result,
      logs: done.logs ?? [],
      renders,
      ms,
      ...(done.error ? { error: done.error, fault: done.fault } : {}),
    },
    done.ok ? 200 : done.status === 422 ? 422 : done.status,
  );
});

const thumb = Effect.gen(function* () {
  const { file } = yield* reached("view");
  const png = yield* (yield* History).thumb(file.id);
  if (Option.isNone(png)) return yield* Effect.fail(notFound("no thumbnail yet"));
  const webp = png.value[8] === 0x57 && png.value[9] === 0x45 && png.value[10] === 0x42 && png.value[11] === 0x50;
  return HttpServerResponse.uint8Array(png.value, {
    contentType: webp ? "image/webp" : "image/png",
    headers: { "cache-control": "private, max-age=10" },
  });
});

const renderPng = Effect.gen(function* () {
  const { file } = yield* reached("view");
  const png = yield* (yield* History).render(file.id, yield* param("name"));
  if (Option.isNone(png)) return yield* Effect.fail(notFound());
  return HttpServerResponse.uint8Array(png.value, {
    contentType: "image/png",
    headers: { "cache-control": "private, max-age=31536000, immutable" },
  });
});

const pdf = Effect.gen(function* () {
  const { file } = yield* reached("view");
  const kind = file.kind;
  if (!exportsPdf(kind)) return yield* Effect.fail(badRequest("PDF export is for Word and PowerPoint files"));
  const { bytes } = yield* (yield* Docserver).content(file.id);
  const out = yield* (yield* Pdf).render(kind, bytes);
  const name = kindFileName(file.name, kind).replace(/\.(docx|pptx)$/i, ".pdf");
  return HttpServerResponse.uint8Array(out, {
    contentType: "application/pdf",
    headers: {
      "content-disposition": `attachment; filename="${name.replaceAll('"', "")}"; filename*=UTF-8''${encodeURIComponent(name)}`,
      "cache-control": "no-store",
    },
  });
});

const blank = Effect.gen(function* () {
  const { who, file } = yield* reached("edit");
  return json(yield* (yield* Ops).blank(file, who.name));
});

const asset = Effect.gen(function* () {
  const { file } = yield* reached("edit");
  const name = decodeURIComponent(yield* param("name"));
  if (!/^[\w.\- ]{1,128}$/.test(name)) return yield* Effect.fail(badRequest("name: letters, digits, dot, dash"));
  return json(yield* (yield* Docserver).putAsset(file.id, name, yield* bytes));
});

export const FileRoutes = HttpRouter.addAll([
  HttpRouter.route("GET", "/f/:id/document", answer(document)),
  HttpRouter.route("PUT", "/f/:id/upload", answer(upload)),
  HttpRouter.route("GET", "/f/:id/versions", answer(versions)),
  HttpRouter.route("POST", "/f/:id/revert", answer(revert)),
  HttpRouter.route("GET", "/f/:id/activity", answer(activity)),
  HttpRouter.route("POST", "/f/:id/exec", answer(exec)),
  HttpRouter.route("GET", "/f/:id/thumb", answer(thumb)),
  HttpRouter.route("GET", "/f/:id/renders/:name", answer(renderPng)),
  HttpRouter.route("GET", "/f/:id/pdf", answer(pdf)),
  HttpRouter.route("POST", "/f/:id/blank", answer(blank)),
  HttpRouter.route("PUT", "/f/:id/assets/:name", answer(asset)),
]);
