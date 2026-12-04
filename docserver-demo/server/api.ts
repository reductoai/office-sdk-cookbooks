import { Effect } from "effect";
import { HttpRouter } from "effect/http";
import {
  FILE_KINDS,
  type FileKind,
  LINK_ACCESS,
  type LinkAccess,
  type Me,
  writerName,
} from "../shared/protocol.ts";
import { PERSON_NAME_MAX, personName } from "../shared/names.ts";
import { badRequest, forbidden } from "./errors.ts";
import { Files } from "./files.ts";
import { answer, body, json, param, signedIn, url } from "./http.ts";
import { allows, fileName, kindFileName, Ops } from "./ops.ts";

const BATCH_MAX = 200;

const kindOf = (value: unknown): FileKind | null =>
  value === undefined ? "docx" : (FILE_KINDS.find((kind) => kind === value) ?? null);

const me = Effect.gen(function* () {
  const who = yield* signedIn;
  return json({ id: who.id, name: who.name } satisfies Me);
});

const rename = Effect.gen(function* () {
  const who = yield* signedIn;
  const name = personName((yield* body).name);
  if (!name) return yield* Effect.fail(badRequest(`name: 1 to ${PERSON_NAME_MAX} characters`));
  yield* (yield* Files).setPersonName(who.id, name);
  return json({ name });
});

const list = Effect.gen(function* () {
  const who = yield* signedIn;
  const ops = yield* Ops;
  const { searchParams } = yield* url;
  const get = (name: string) => searchParams.get(name) ?? undefined;
  const kind = FILE_KINDS.find((each) => each === get("kind"));
  const limit = Number(get("limit"));
  const page = yield* (yield* Files).list(who.id, {
    kind,
    shared: get("shared") === "1",
    text: get("q"),
    cursor: get("cursor"),
    ...(limit > 0 ? { limit } : {}),
  });
  return json({ files: page.files.map(({ role, ...file }) => ops.view(file, role)), next: page.next });
});

const create = Effect.gen(function* () {
  const who = yield* signedIn;
  const input = yield* body;
  const kind = kindOf(input.kind);
  if (!kind) return yield* Effect.fail(badRequest(`kind must be one of: ${FILE_KINDS.join(", ")}`));
  const made = yield* (yield* Ops).create(who, {
    kind,
    name: fileName(input.name),
    blank: input.blank === true,
    agent: writerName(input.agent) ?? undefined,
  });
  return json(made, 201);
});

const removeMany = Effect.gen(function* () {
  const who = yield* signedIn;
  const { ids } = yield* body;
  const valid =
    Array.isArray(ids) &&
    ids.length > 0 &&
    ids.length <= BATCH_MAX &&
    ids.every((each) => typeof each === "string" && each.length > 0);
  if (!valid) return yield* Effect.fail(badRequest(`ids: 1 to ${BATCH_MAX} file ids`));
  const wanted = [...new Set(ids as string[])];
  const deleted = yield* (yield* Files).removeOwned(who.id, wanted);
  const gone = new Set(deleted);
  return json({ deleted, skipped: wanted.filter((each) => !gone.has(each)) });
});

const one = Effect.gen(function* () {
  const who = yield* signedIn;
  const ops = yield* Ops;
  const { file, role } = yield* ops.reach(yield* param("id"), who, "view");
  if (role !== "owner") yield* (yield* Files).visit(file.id, who.id);
  return json({ file: ops.view(file, role) });
});

const removeOne = Effect.gen(function* () {
  const who = yield* signedIn;
  const { file, role } = yield* (yield* Ops).reach(yield* param("id"), who, "view");
  if (role !== "owner") return yield* Effect.fail(forbidden("only the owner can delete a file"));
  yield* (yield* Files).remove(file.id);
  return json({ ok: true });
});

const patch = Effect.gen(function* () {
  const who = yield* signedIn;
  const ops = yield* Ops;
  const files = yield* Files;
  const { file, role } = yield* ops.reach(yield* param("id"), who, "view");
  const input = yield* body;
  const name = input.name === undefined ? undefined : fileName(input.name);
  if (name === null) return yield* Effect.fail(badRequest("name: 1 to 200 characters"));
  const linkAccess = input.linkAccess as LinkAccess | undefined;
  if (linkAccess !== undefined && !LINK_ACCESS.includes(linkAccess)) {
    return yield* Effect.fail(badRequest(`linkAccess must be one of: ${LINK_ACCESS.join(", ")}`));
  }
  if (name !== undefined && !allows(role, "edit")) return yield* Effect.fail(forbidden("view only"));
  if (linkAccess !== undefined && role !== "owner") {
    return yield* Effect.fail(forbidden("only the owner can change link access"));
  }
  yield* files.update(file.id, { name: name === undefined ? undefined : kindFileName(name, file.kind), linkAccess });
  return json({ file: ops.view((yield* files.file(file.id))!, role) });
});

export const ApiRoutes = HttpRouter.addAll([
  HttpRouter.route("GET", "/api/me", answer(me)),
  HttpRouter.route("PATCH", "/api/me", answer(rename)),
  HttpRouter.route("GET", "/api/files", answer(list)),
  HttpRouter.route("POST", "/api/files", answer(create)),
  HttpRouter.route("DELETE", "/api/files", answer(removeMany)),
  HttpRouter.route("GET", "/api/files/:id", answer(one)),
  HttpRouter.route("DELETE", "/api/files/:id", answer(removeOne)),
  HttpRouter.route("PATCH", "/api/files/:id", answer(patch)),
]);
