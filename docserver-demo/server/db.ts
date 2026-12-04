import { SqliteClient, SqliteMigrator } from "@effect/sql-sqlite-node";
import { Effect, Layer } from "effect";
import { Migrator, SqlClient } from "effect/sql";
import { join } from "node:path";
import { AppConfig } from "./config.ts";

const migrations = Migrator.fromRecord({
  "0001_init": Effect.gen(function* () {
    const sql = yield* SqlClient.SqlClient;
    yield* sql`CREATE TABLE files (
      id TEXT PRIMARY KEY,
      kind TEXT NOT NULL,
      name TEXT NOT NULL,
      owner TEXT NOT NULL,
      link_access TEXT NOT NULL DEFAULT 'none',
      created_at INTEGER NOT NULL,
      updated_at INTEGER NOT NULL,
      deleted_at INTEGER,
      bytes INTEGER NOT NULL DEFAULT 0,
      last_seq INTEGER NOT NULL DEFAULT 0
    )`;
    yield* sql`CREATE INDEX files_owner ON files (owner, updated_at)`;
    yield* sql`CREATE TABLE people (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL
    )`;
    yield* sql`CREATE TABLE visits (
      file_id TEXT NOT NULL,
      person TEXT NOT NULL,
      at INTEGER NOT NULL,
      PRIMARY KEY (file_id, person)
    )`;
    yield* sql`CREATE INDEX visits_person ON visits (person)`;
    yield* sql`CREATE TABLE versions (
      file_id TEXT NOT NULL,
      version INTEGER NOT NULL,
      seq INTEGER NOT NULL,
      author TEXT NOT NULL,
      kind TEXT NOT NULL,
      since INTEGER NOT NULL,
      at INTEGER NOT NULL,
      edits INTEGER NOT NULL DEFAULT 1,
      bytes INTEGER NOT NULL DEFAULT 0,
      PRIMARY KEY (file_id, version)
    )`;
    yield* sql`CREATE TABLE events (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      file_id TEXT NOT NULL,
      seq INTEGER NOT NULL,
      type TEXT NOT NULL,
      at INTEGER NOT NULL,
      body TEXT NOT NULL,
      op INTEGER
    )`;
    yield* sql`CREATE UNIQUE INDEX events_op ON events (file_id, op)`;
    yield* sql`CREATE INDEX events_file ON events (file_id, at)`;
  }),
});

export const SqlLive = Layer.unwrap(
  Effect.gen(function* () {
    const { dataDir } = yield* AppConfig;
    const client = SqliteClient.layer({ filename: join(dataDir, "office.db") });
    return SqliteMigrator.layer({ loader: migrations }).pipe(Layer.provideMerge(client));
  }),
);
