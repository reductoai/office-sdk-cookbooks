import { blankDocumentBytes } from "@reductoai/docx/blank";
import { blankPresentationBytes } from "@reductoai/pptx/blank";
import { blankWorkbookBytes } from "@reductoai/xlsx/blank";
import { Context, Effect, Layer } from "effect";
import { randomBytes } from "node:crypto";
import {
  DEFAULT_NAME,
  type FileKind,
  type FileRole,
  type FileView,
  KIND_FORMAT,
  NAME_MAX,
} from "../shared/protocol.ts";
import { AppConfig } from "./config.ts";
import { Docserver } from "./docserver.ts";
import { badRequest, DocserverError, forbidden, HttpError, notFound } from "./errors.ts";
import { type FileRow, Files, type Principal } from "./files.ts";
import { History } from "./history.ts";
import { Hub } from "./hub.ts";

const newId = () => randomBytes(16).toString("hex");

const RANK: Record<FileRole, number> = { view: 1, edit: 2, owner: 3 };

export const allows = (role: FileRole, need: FileRole) => RANK[role] >= RANK[need];

function roleOf(file: FileRow, who: Principal): FileRole | null {
  if (who.id === file.owner) return "owner";
  return file.linkAccess === "none" ? null : file.linkAccess;
}

export function fileName(value: unknown): string | null {
  if (typeof value !== "string") return null;
  const name = value.replace(/[\u0000-\u001f\u007f/\\]/g, "").trim();
  return name && name.length <= NAME_MAX ? name : null;
}

/** The name with the kind's extension, so a download opens in the right app. */
export function kindFileName(name: string, kind: FileKind): string {
  const ext = KIND_FORMAT[kind].ext;
  return name.toLowerCase().endsWith(ext) ? name : `${name}${ext}`;
}

/** A deck or workbook by its bytes' main part; anything else is a Word file. */
function sniffKind(bytes: Uint8Array): FileKind | null {
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) return null;
  const text = new TextDecoder("latin1").decode(bytes.subarray(0, Math.min(bytes.length, 64 * 1024)));
  if (text.includes("ppt/")) return "pptx";
  if (text.includes("xl/")) return "xlsx";
  if (text.includes("word/")) return "docx";
  return null;
}

const make = Effect.gen(function* () {
  const config = yield* AppConfig;
  const files = yield* Files;
  const docserver = yield* Docserver;
  const history = yield* History;
  const hub = yield* Hub;

  const view = (file: FileRow, role: FileRole): FileView => {
    const s = `${config.appUrl}/f/${file.id}`;
    return {
      id: file.id,
      kind: file.kind,
      name: file.name,
      owner: file.ownerName,
      linkAccess: file.linkAccess,
      createdAt: file.createdAt,
      updatedAt: file.updatedAt,
      role,
      link: `${config.appUrl}/d/${file.id}`,
      execUrl: `${s}/exec`,
      documentUrl: `${s}/document`,
      pdfUrl: `${s}/pdf`,
      assetsUrl: `${s}/assets/`,
    };
  };

  /** The file and the caller's role, or a refusal that does not tell a stranger the file exists. */
  const reach = Effect.fn("Ops.reach")(function* (id: string, who: Principal, need: FileRole) {
    const file = yield* files.file(id);
    const role = file && file.deletedAt === null ? roleOf(file, who) : null;
    if (!file || !role) return yield* Effect.fail(notFound());
    if (!allows(role, need)) return yield* Effect.fail(forbidden(`you can ${role} this file; this needs ${need}`));
    return { file, role };
  });

  /** A blank file of the kind: one empty page, slide or sheet. */
  const blankBytes = (kind: FileKind) =>
    kind === "pptx"
      ? Effect.sync(blankPresentationBytes)
      : kind === "xlsx"
        ? Effect.sync(blankWorkbookBytes)
        : Effect.promise(blankDocumentBytes);

  const hasDocument = (id: string) => Effect.map(files.lastVersion(id), (row) => row !== undefined);

  /** A new file: blank now, or waiting for its bytes at `uploadUrl`. */
  const create = Effect.fn("Ops.create")(function* (
    who: Principal,
    input: { kind: FileKind; name?: string | null | undefined; blank: boolean; agent?: string | undefined },
  ) {
    const id = newId();
    const name = kindFileName(input.name ?? DEFAULT_NAME[input.kind], input.kind);
    const author = input.agent ?? who.name;
    yield* files.create({ id, kind: input.kind, name, owner: who.id });
    if (input.blank) {
      const bytes = yield* blankBytes(input.kind);
      const made = yield* docserver
        .create(id, input.kind, name, bytes, author)
        .pipe(Effect.tapError(() => files.forget(id)));
      yield* history.started(id, { author, kind: "blank", name, seq: made.seq });
    }
    const file = yield* files.file(id);
    return {
      file: view(file!, "owner"),
      uploadUrl: `${config.appUrl}/f/${id}/upload`,
    };
  });

  /** The file's bytes: its first upload, or new bytes over the live document. */
  const upload = Effect.fn("Ops.upload")(function* (
    file: FileRow,
    bytes: Uint8Array,
    author: string,
    name?: string | null,
  ) {
    if (bytes.length === 0) return yield* Effect.fail(badRequest("empty file"));
    const kind = sniffKind(bytes);
    if (kind !== file.kind) {
      return yield* Effect.fail(
        new HttpError({ status: 415, message: `expected a ${KIND_FORMAT[file.kind].ext} file` }),
      );
    }
    const label = name ? kindFileName(name, file.kind) : file.name;
    yield* history.exclusive(
      file.id,
      Effect.gen(function* () {
        if (!(yield* hasDocument(file.id))) {
          const made = yield* docserver.create(file.id, file.kind, label, bytes, author);
          yield* history.started(file.id, { author, kind: "upload", name: label, seq: made.seq });
          return;
        }
        yield* history.replaced(file.id, { author, bytes, kind: "upload", name: label });
      }),
    );
  });

  /** A blank document: the file's first, or a new version over the live one. */
  const blank = Effect.fn("Ops.blank")(function* (file: FileRow, author: string) {
    const bytes = yield* blankBytes(file.kind);
    return yield* history.exclusive(
      file.id,
      Effect.gen(function* () {
        if (!(yield* hasDocument(file.id))) {
          const made = yield* docserver.create(file.id, file.kind, file.name, bytes, author);
          const version = yield* history.started(file.id, { author, kind: "blank", name: file.name, seq: made.seq });
          return { version };
        }
        const done = yield* history.replaced(file.id, { author, bytes, kind: "upload", name: file.name });
        return { version: done.version };
      }),
    );
  });

  const exec = Effect.fn("Ops.exec")(function* (
    file: FileRow,
    input: { code: string; intent?: string | undefined; author: string },
  ) {
    if (!(yield* hasDocument(file.id))) return yield* Effect.fail(new HttpError({ status: 409, message: "the file has no document yet" }));
    yield* history.watch(file.id);
    const started = Date.now();
    const runId = newId();
    yield* hub.publish(file.id, {
      type: "exec_start",
      id: runId,
      code: input.code,
      at: started,
      author: input.author,
      ...(input.intent ? { intent: input.intent } : {}),
    });
    const answer = yield* docserver
      .exec(file.id, { ...input, clientOpId: runId })
      .pipe(Effect.ensuring(hub.publish(file.id, { type: "exec_end", id: runId })));
    const ms = Date.now() - started;
    const event = yield* history.executed(file.id, { ...input, answer, ms });
    return { answer, ms, renders: event.type === "exec" ? event.renders : [] };
  });

  return { view, reach, create, upload, blank, exec };
});

export class Ops extends Context.Service<Ops, Effect.Success<typeof make>>()("office/Ops") {
  static readonly layer = Layer.effect(Ops, make);
}
