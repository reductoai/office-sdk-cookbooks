import { Context, Effect, Layer } from "effect";
import { SqlClient } from "effect/sql";
import { defaultName } from "../shared/names.ts";
import type { FileKind, FileRole, LinkAccess, VersionKind } from "../shared/protocol.ts";

const LIST_PAGE = 50;
const LIST_MAX = 200;

export type FileRow = {
  id: string;
  kind: FileKind;
  name: string;
  owner: string;
  ownerName: string;
  linkAccess: LinkAccess;
  createdAt: number;
  updatedAt: number;
  deletedAt: number | null;
};

/** The browser behind a request, by the id in its cookie. */
export type Principal = { id: string; name: string };

type ListedFile = FileRow & { role: FileRole };
type ListQuery = {
  kind?: FileKind | undefined;
  shared?: boolean | undefined;
  text?: string | undefined;
  cursor?: string | undefined;
  limit?: number | undefined;
};
type ListPage = { files: ListedFile[]; next: string | null };

type VersionRow = {
  version: number;
  seq: number;
  author: string;
  kind: VersionKind;
  since: number;
  at: number;
  edits: number;
  bytes: number;
};

type EventRow = { id: number; seq: number; type: string; at: number; body: string };

const cursorOf = (row: ListedFile) => `${row.updatedAt}.${row.id}`;

function parseCursor(cursor: string | undefined): [number, string] | [null, null] {
  const match = /^(\d+)\.([\w-]+)$/.exec(cursor ?? "");
  return match ? [Number(match[1]), match[2]!] : [null, null];
}

const likePattern = (text: string) => `%${text.replace(/[\\%_]/g, (c) => `\\${c}`)}%`;

type RawFile = Omit<FileRow, "ownerName" | "linkAccess" | "createdAt" | "updatedAt" | "deletedAt"> & {
  owner_name?: string | null;
  link_access: LinkAccess;
  created_at: number;
  updated_at: number;
  deleted_at: number | null;
  role?: FileRole;
};

const toFile = (row: RawFile): FileRow => ({
  id: row.id,
  kind: row.kind,
  name: row.name,
  owner: row.owner,
  ownerName: row.owner_name ?? defaultName(row.owner),
  linkAccess: row.link_access,
  createdAt: row.created_at,
  updatedAt: row.updated_at,
  deletedAt: row.deleted_at,
});

const make = Effect.gen(function* () {
  const sql = yield* SqlClient.SqlClient;
  const die = <A, E, R>(effect: Effect.Effect<A, E, R>) => Effect.orDie(effect);

  const file = Effect.fn("Files.file")(function* (id: string) {
    const rows = yield* die(
      sql<RawFile>`SELECT f.*, p.name AS owner_name FROM files f LEFT JOIN people p ON p.id = f.owner WHERE f.id = ${id}`,
    );
    return rows[0] ? toFile(rows[0]) : undefined;
  });

  const create = (row: { id: string; kind: FileKind; name: string; owner: string }, at = Date.now()) =>
    die(
      sql`INSERT INTO files (id, kind, name, owner, link_access, created_at, updated_at)
        VALUES (${row.id}, ${row.kind}, ${row.name}, ${row.owner}, 'none', ${at}, ${at})`,
    ).pipe(Effect.asVoid);

  const forget = (id: string) => die(sql`DELETE FROM files WHERE id = ${id}`).pipe(Effect.asVoid);

  const update = Effect.fn("Files.update")(function* (
    id: string,
    change: { name?: string | undefined; linkAccess?: LinkAccess | undefined },
    at = Date.now(),
  ) {
    if (change.name !== undefined)
      yield* die(sql`UPDATE files SET name = ${change.name}, updated_at = ${at} WHERE id = ${id}`);
    if (change.linkAccess !== undefined)
      yield* die(sql`UPDATE files SET link_access = ${change.linkAccess} WHERE id = ${id}`);
  });

  const touch = (id: string, bytes: number | null, at = Date.now()) =>
    die(
      bytes === null
        ? sql`UPDATE files SET updated_at = ${at} WHERE id = ${id}`
        : sql`UPDATE files SET updated_at = ${at}, bytes = ${bytes} WHERE id = ${id}`,
    ).pipe(Effect.asVoid);

  const remove = (id: string, at = Date.now()) =>
    die(sql`UPDATE files SET deleted_at = ${at} WHERE id = ${id}`).pipe(Effect.asVoid);

  const removeOwned = Effect.fn("Files.removeOwned")(function* (
    owner: string,
    ids: readonly string[],
    at = Date.now(),
  ) {
    if (ids.length === 0) return [] as string[];
    const rows = yield* die(
      sql<{ id: string }>`UPDATE files SET deleted_at = ${at} WHERE owner = ${owner} AND deleted_at IS NULL
        AND id IN (SELECT value FROM json_each(${JSON.stringify(ids)})) RETURNING id`,
    );
    return rows.map((row) => row.id);
  });

  /** Owned files, and files of others this person opened by a link that still lets them in. */
  const list = Effect.fn("Files.list")(function* (person: string, query: ListQuery = {}) {
    const limit = Math.min(Math.max(1, Math.floor(query.limit ?? LIST_PAGE)), LIST_MAX);
    const text = query.text?.trim();
    const pattern = text ? likePattern(text) : null;
    const kind = query.kind ?? null;
    const [after, afterId] = parseCursor(query.cursor);
    const where = sql`f.deleted_at IS NULL
      AND (${kind} IS NULL OR f.kind = ${kind})
      AND (${pattern} IS NULL OR f.name LIKE ${pattern} ESCAPE '\\' OR p.name LIKE ${pattern} ESCAPE '\\')
      AND (${after} IS NULL OR f.updated_at < ${after} OR (f.updated_at = ${after} AND f.id < ${afterId}))`;
    const shared = sql`SELECT f.*, p.name AS owner_name, f.link_access AS role FROM files f
      JOIN visits v ON v.file_id = f.id LEFT JOIN people p ON p.id = f.owner
      WHERE v.person = ${person} AND f.owner <> ${person} AND f.link_access <> 'none' AND ${where}`;
    const rows = yield* die(
      query.shared
        ? sql<RawFile>`${shared} ORDER BY updated_at DESC, id DESC LIMIT ${limit + 1}`
        : sql<RawFile>`SELECT f.*, p.name AS owner_name, 'owner' AS role FROM files f
            LEFT JOIN people p ON p.id = f.owner WHERE f.owner = ${person} AND ${where}
            UNION ALL ${shared} ORDER BY updated_at DESC, id DESC LIMIT ${limit + 1}`,
    );
    const files = rows.slice(0, limit).map((row) => ({ ...toFile(row), role: row.role ?? "view" }));
    return { files, next: rows.length > limit ? cursorOf(files[files.length - 1]!) : null } satisfies ListPage;
  });

  const visit = (id: string, person: string, at = Date.now()) =>
    die(
      sql`INSERT INTO visits (file_id, person, at) VALUES (${id}, ${person}, ${at})
        ON CONFLICT (file_id, person) DO UPDATE SET at = excluded.at`,
    ).pipe(Effect.asVoid);

  const personName = (id: string) =>
    die(sql<{ name: string }>`SELECT name FROM people WHERE id = ${id}`).pipe(Effect.map((rows) => rows[0]?.name));

  const setPersonName = (id: string, name: string) =>
    die(
      sql`INSERT INTO people (id, name) VALUES (${id}, ${name}) ON CONFLICT (id) DO UPDATE SET name = excluded.name`,
    ).pipe(Effect.asVoid);

  // History

  const versions = (id: string) =>
    die(
      sql<VersionRow>`SELECT version, seq, author, kind, since, at, edits, bytes FROM versions
        WHERE file_id = ${id} ORDER BY version ASC`,
    ).pipe(Effect.map((rows) => [...rows]));

  const lastVersion = (id: string) =>
    die(
      sql<VersionRow>`SELECT version, seq, author, kind, since, at, edits, bytes FROM versions
        WHERE file_id = ${id} ORDER BY version DESC LIMIT 1`,
    ).pipe(Effect.map((rows) => rows[0]));

  const version = (id: string, n: number) =>
    die(
      sql<VersionRow>`SELECT version, seq, author, kind, since, at, edits, bytes FROM versions
        WHERE file_id = ${id} AND version = ${n}`,
    ).pipe(Effect.map((rows) => rows[0]));

  const putVersion = (id: string, row: VersionRow) =>
    die(
      sql`INSERT INTO versions (file_id, version, seq, author, kind, since, at, edits, bytes)
        VALUES (${id}, ${row.version}, ${row.seq}, ${row.author}, ${row.kind}, ${row.since}, ${row.at},
          ${row.edits}, ${row.bytes})
        ON CONFLICT (file_id, version) DO UPDATE SET seq = excluded.seq, author = excluded.author,
          kind = excluded.kind, at = excluded.at, edits = excluded.edits, bytes = excluded.bytes`,
    ).pipe(Effect.asVoid);

  const events = (id: string, limit = 200) =>
    die(
      sql<EventRow>`SELECT id, seq, type, at, body FROM events WHERE file_id = ${id}
        ORDER BY at DESC, id DESC LIMIT ${limit}`,
    ).pipe(Effect.map((rows) => [...rows].reverse()));

  /** `op` names the docserver op an event stands for, so a second record of it is a no-op unless `replace`. Answers the event's id, its wire `seq`. */
  const addEvent = (
    id: string,
    event: { seq: number; type: string; at: number; body: unknown; op?: number | undefined },
    replace = false,
  ) => {
    const body = JSON.stringify(event.body);
    const op = event.op ?? null;
    return die(
      replace && op !== null
        ? sql`INSERT INTO events (file_id, seq, type, at, body, op) VALUES (${id}, ${event.seq}, ${event.type},
            ${event.at}, ${body}, ${op}) ON CONFLICT (file_id, op) DO UPDATE SET body = excluded.body RETURNING id`
        : sql`INSERT OR IGNORE INTO events (file_id, seq, type, at, body, op) VALUES (${id}, ${event.seq},
            ${event.type}, ${event.at}, ${body}, ${op}) RETURNING id`,
    ).pipe(Effect.map((rows) => (rows as ReadonlyArray<{ id: number }>)[0]?.id));
  };

  const lastSeq = (id: string) =>
    die(sql<{ last_seq: number }>`SELECT last_seq FROM files WHERE id = ${id}`).pipe(
      Effect.map((rows) => rows[0]?.last_seq ?? 0),
    );

  const setLastSeq = (id: string, seq: number) =>
    die(sql`UPDATE files SET last_seq = ${seq} WHERE id = ${id} AND last_seq < ${seq}`).pipe(Effect.asVoid);

  return {
    file,
    create,
    forget,
    update,
    touch,
    remove,
    removeOwned,
    list,
    visit,
    personName,
    setPersonName,
    versions,
    lastVersion,
    version,
    putVersion,
    events,
    addEvent,
    lastSeq,
    setLastSeq,
  };
});

export class Files extends Context.Service<Files, Effect.Success<typeof make>>()("office/Files") {
  static readonly layer = Layer.effect(Files, make);
}
