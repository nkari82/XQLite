// src/index.ts
//
// XQLite GraphQL Server — Pure Main DB + Admin ATTACH + Row-State Cache
// - main(<project>.sqlite): 순수 데이터만 (id + 비즈니스 컬럼들)
// - admin(<project>.admin.sqlite):
//     _meta(max_row_version), _events(row_version,ts,table,row_key,deleted,cells),
//     _row_state(table,row_key,row_version,ts,deleted),
//     _audit_log, _presence, _locks
// - upsert/delete: 이벤트 기록 + row_state 즉시 갱신 (O(1) 최신상태 조회)
// - rowsSnapshot: main ⨝ row_state 를 서버에서 조인해 스냅샷 제공
// - project: null/"" -> "default"
// - “_” 프리픽스 사용자 테이블 자동 이관(main → admin)
// - meta.schema_hash 제공(스키마 변화 감지용)
//
// deps:
//   npm i graphql graphql-yoga graphql-type-json better-sqlite3
//   npm i -D ts-node typescript @types/node
//
// run:
//   ts-node --transpile-only src/index.ts
//

import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import Database from 'better-sqlite3';
import { createServer } from 'http';
import { createSchema, createYoga, createPubSub } from 'graphql-yoga';
import { GraphQLJSON } from 'graphql-type-json';

// ────────────────────────────────────────────────────────────
// ENV
// ────────────────────────────────────────────────────────────
const PORT = process.env.PORT ? Number(process.env.PORT) : 4000;
const DATA_DIR = process.env.XQLITE_DATA_DIR || path.resolve(process.cwd(), 'data');
const PROJECT_FALLBACK = 'default';
const READONLY = process.env.XQLITE_READONLY === '1';

const PRESENCE_TTL_MS = 10_000;
const LOCK_TTL_MS = 10_000;
const CLEAN_INTERVAL_MS = 5_000;
const BROADCAST_BACKSCAN = 1024;

// ────────────────────────────────────────────────────────────
// helpers
// ────────────────────────────────────────────────────────────
function nowMs(): number { return Date.now(); }
function normalizeProject(input?: string | null): string { const v = (input ?? '').trim(); return v || PROJECT_FALLBACK; }
function ensureDir(p: string) { if (!fs.existsSync(p)) fs.mkdirSync(p, { recursive: true }); }
function applyPragmasTo(db: Database.Database, schema?: string) {
  const prefix = schema ? `${schema}.` : '';
  db.pragma(`${prefix}journal_mode = WAL`);
  db.pragma(`${prefix}synchronous = NORMAL`);
  db.pragma(`${prefix}busy_timeout = 5000`);
  db.pragma(`foreign_keys = ON`);
}
function escapeIdent(name: string): string { return `"${String(name).replace(/"/g, '""')}"`; }
function capInt32(n: number): number { if (!Number.isFinite(n)) return 0; return Math.max(Math.min(n | 0, 2147483647), -2147483648); }
function dataPath(project: string) { ensureDir(DATA_DIR); return path.join(DATA_DIR, `${project}.sqlite`); }
function adminPath(project: string) { ensureDir(DATA_DIR); return path.join(DATA_DIR, `${project}.admin.sqlite`); }
function projectFromCtx(ctx: any): string | undefined {
  try {
    // yoga의 WHATWG Headers 또는 일반 객체 모두 대응
    const h = ctx?.request?.headers;
    if (typeof h?.get === 'function') return h.get('x-project') ?? undefined;
    const raw = (h?.['x-project'] ?? h?.['X-Project'] ?? h?.['X-project']);
    return (typeof raw === 'string' ? raw : undefined);
  } catch { return undefined; }
}
function bundleFrom(ctx: any, projectArg?: string | null): DBBundle {
  const p = normalizeProject(projectArg ?? projectFromCtx(ctx) ?? null);
  return openBundle(p);
}

/** storage class mapping */
function sqlType(t?: string | null) {
  const raw = (t ?? '').trim().toLowerCase();
  if (!raw) return 'TEXT';
  const head = raw.split(/[\s•,;|]+/)[0];
  if (head === 'integer' || head === 'int') return 'INTEGER';
  if (head === 'real' || head === 'float' || head === 'double' || head === 'numeric') return 'REAL';
  if (head === 'bool' || head === 'boolean') return 'INTEGER';
  if (head === 'json') return 'TEXT';
  if (head === 'date' || head === 'datetime' || head === 'timestamp') return 'TEXT';
  if (head === 'text' || head === 'string') return 'TEXT';
  return head.toUpperCase();
}

// ────────────────────────────────────────────────────────────
type DBBundle = {
  project: string;
  db: Database.Database; // main connection (admin ATTACH)
  stmts: {
    // admin
    getMetaVersion: Database.Statement;
    setMetaVersion: Database.Statement;
    selectMaxVersion: Database.Statement;
    selectMaxByTable: Database.Statement;

    insertEvent: Database.Statement;
    selectEventsSince: Database.Statement;

    presenceUpsert: Database.Statement;
    presenceListLive: Database.Statement;
    presenceCleanup: Database.Statement;

    lockAcquire: Database.Statement;
    lockReleaseBy: Database.Statement;
    lockCleanup: Database.Statement;

    auditInsert: Database.Statement;
    auditSince: Database.Statement;

    // row_state
    rowStateUpsert: Database.Statement;
    rowStateGetAll: Database.Statement;
    rowStateGetKeys: (count: number) => Database.Statement;

    // data helpers
    selectPk: (table: string) => string;
    tableInfo: (table: string) => Array<{ name: string; type: string | null; notnull: number; pk: number }>;
    selectRowByPk: (table: string, pkName: string, id: string | number) => any;
  };
};

const dbCache = new Map<string, DBBundle>();

const FORBIDDEN_IN_MAIN = new Set<string>(['_meta', '_events', '_presence', '_locks', '_audit_log', '_row_state']);

// ────────────────────────────────────────────────────────────
function migrateUnderscoreTablesToAdmin(db: Database.Database) {
  const tables = db.prepare(`SELECT name, sql FROM main.sqlite_master WHERE type='table'`).all() as Array<{ name: string; sql: string | null }>;
  const idxs = db.prepare(`SELECT name, tbl_name, sql FROM main.sqlite_master WHERE type='index' AND sql IS NOT NULL`).all() as Array<{ name: string; tbl_name: string; sql: string }>;
  const trgs = db.prepare(`SELECT name, tbl_name, sql FROM main.sqlite_master WHERE type='trigger' AND sql IS NOT NULL`).all() as Array<{ name: string; tbl_name: string; sql: string }>;

  const targets = tables.filter(t => t.name.startsWith('_') && !FORBIDDEN_IN_MAIN.has(t.name));
  if (targets.length === 0) return;

  const tx = db.transaction(() => {
    for (const t of targets) {
      const name = t.name;
      const createSQL = (t.sql ?? '').trim();
      if (!createSQL) {
        const cols = (db.prepare(`PRAGMA main.table_info(${escapeIdent(name)})`).all() as any[]).map(c => escapeIdent(c.name)).join(',');
        db.exec(`CREATE TABLE IF NOT EXISTS admin.${escapeIdent(name)} AS SELECT ${cols || '*'} FROM main.${escapeIdent(name)} WHERE 0`);
      } else {
        const ddl = createSQL.replace(/^\s*CREATE\s+TABLE\s+(IF\s+NOT\s+EXISTS\s+)?((["`\[]?).+?\3)/i,
          (_m, ifexists) => `CREATE TABLE ${ifexists ?? ''}admin.${escapeIdent(name)}`);
        db.exec(ddl);
      }

      const mainCols = (db.prepare(`PRAGMA main.table_info(${escapeIdent(name)})`).all() as Array<{ name: string }>).map(c => c.name);
      const adminCols = (db.prepare(`PRAGMA admin.table_info(${escapeIdent(name)})`).all() as Array<{ name: string }>).map(c => c.name);
      const common = mainCols.filter(c => adminCols.includes(c));
      if (common.length > 0) {
        const colsList = common.map(escapeIdent).join(',');
        db.exec(`INSERT INTO admin.${escapeIdent(name)}(${colsList}) SELECT ${colsList} FROM main.${escapeIdent(name)}`);
      }

      const idxOfTable = idxs.filter(ix => ix.tbl_name === name);
      for (const ix of idxOfTable) {
        const idxDDL = ix.sql
          .replace(/^\s*CREATE\s+INDEX\s+(IF\s+NOT\s+EXISTS\s+)?/i, m => `${m}admin.`)
          .replace(new RegExp(`ON\\s+(${escapeRegex(name)}|${escapeRegex('"' + name + '"')})`, 'i'),
            _m => `ON admin.${escapeIdent(name)}`);
        try { db.exec(idxDDL); } catch { }
      }

      const trgOfTable = trgs.filter(tr => tr.tbl_name === name);
      if (trgOfTable.length > 0) {
        console.warn(`[WARN] Triggers on ${name} detected; migration skipped. Please recreate them on admin manually.`);
      }

      db.exec(`DROP TABLE main.${escapeIdent(name)}`);
      console.log(`[MIGRATE] Moved table ${name} → admin.${name}`);
    }
  });
  tx();
}

function escapeRegex(s: string) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

function assertDataSchemaIsPure(db: Database.Database) {
  const rows = db.prepare(`SELECT name FROM main.sqlite_master WHERE type='table'`).all() as Array<{ name: string }>;
  const names = new Set(rows.map(r => r.name));

  const forbidden = ['_meta', '_events', '_presence', '_locks', '_audit_log', '_row_state'];
  const foundStd = forbidden.filter(n => names.has(n));
  if (foundStd.length) throw new Error(`Admin tables must NOT exist in main: ${foundStd.join(', ')}`);

  const stray = [...names].filter(n => n.startsWith('_'));
  if (stray.length) throw new Error(`Underscore-prefixed tables are not allowed in main: ${stray.join(', ')}`);
}

// ────────────────────────────────────────────────────────────
function openBundle(projectRaw?: string | null): DBBundle {
  const project = normalizeProject(projectRaw);
  const cached = dbCache.get(project);
  if (cached) return cached;

  const db = new Database(dataPath(project), READONLY ? { readonly: true } : {});
  applyPragmasTo(db);

  const ap = adminPath(project).replace(/"/g, '""');
  db.exec(`ATTACH DATABASE "${ap}" AS admin;`);
  applyPragmasTo(db, 'admin');

  db.exec(`
    CREATE TABLE IF NOT EXISTS admin._meta (key TEXT PRIMARY KEY, value TEXT);
    CREATE TABLE IF NOT EXISTS admin._events (
      row_version INTEGER PRIMARY KEY,
      ts         REAL    NOT NULL,
      table_name TEXT    NOT NULL,
      row_key    TEXT    NOT NULL,
      deleted    INTEGER NOT NULL DEFAULT 0,
      cells      TEXT    NOT NULL
    );
    CREATE TABLE IF NOT EXISTS admin._row_state (
      table_name  TEXT    NOT NULL,
      row_key     TEXT    NOT NULL,
      row_version INTEGER NOT NULL,
      ts          REAL    NOT NULL,
      deleted     INTEGER NOT NULL DEFAULT 0,
      PRIMARY KEY (table_name, row_key)
    );
    CREATE TABLE IF NOT EXISTS admin._presence (
      nickname  TEXT NOT NULL,
      sheet     TEXT,
      cell      TEXT,
      updated_at REAL NOT NULL,
      PRIMARY KEY (nickname)
    );
    CREATE TABLE IF NOT EXISTS admin._locks (
      cell TEXT PRIMARY KEY,
      by   TEXT NOT NULL,
      updated_at REAL NOT NULL
    );
    CREATE TABLE IF NOT EXISTS admin._audit_log (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      ts REAL NOT NULL,
      user TEXT NOT NULL,
      table_name TEXT NOT NULL,
      row_key TEXT NOT NULL,
      column TEXT,
      old_value TEXT,
      new_value TEXT,
      row_version INTEGER NOT NULL
    );
    CREATE INDEX IF NOT EXISTS admin._events_rowver    ON _events(row_version);
    CREATE INDEX IF NOT EXISTS admin._events_tablekey  ON _events(table_name, row_key);
    CREATE INDEX IF NOT EXISTS admin._row_state_table  ON _row_state(table_name);
    CREATE INDEX IF NOT EXISTS admin._presence_updated ON _presence(updated_at);
    CREATE INDEX IF NOT EXISTS admin._locks_updated    ON _locks(updated_at);
    CREATE INDEX IF NOT EXISTS admin._audit_rowver     ON _audit_log(row_version);
  `);

  if (!READONLY) {
    try { migrateUnderscoreTablesToAdmin(db); }
    catch (e) { console.warn('[WARN] migration failed:', (e as any)?.message ?? e); }
  }

  assertDataSchemaIsPure(db);

  const getMetaVersion = db.prepare(`SELECT value FROM admin._meta WHERE key='max_row_version'`);
  const setMetaVersion = db.prepare(`
    INSERT INTO admin._meta(key, value) VALUES('max_row_version', @v)
    ON CONFLICT(key) DO UPDATE SET value=@v
  `);
  if (!getMetaVersion.get()) setMetaVersion.run({ v: '0' });

  const stmts = {
    getMetaVersion,
    setMetaVersion,
    selectMaxVersion: db.prepare(`SELECT CAST(value AS INTEGER) AS v FROM admin._meta WHERE key='max_row_version'`),
    selectMaxByTable: db.prepare(`
      SELECT table_name as t, MAX(row_version) AS v
      FROM admin._row_state
      GROUP BY table_name
    `),

    insertEvent: db.prepare(`
      INSERT INTO admin._events(row_version, ts, table_name, row_key, deleted, cells)
      VALUES(@row_version, @ts, @table_name, @row_key, @deleted, @cells)
    `),
    selectEventsSince: db.prepare(`
      SELECT row_version, ts, table_name, row_key, deleted, cells
      FROM admin._events
      WHERE row_version > @since
      ORDER BY row_version ASC
    `),

    presenceUpsert: db.prepare(`
      INSERT INTO admin._presence(nickname, sheet, cell, updated_at)
      VALUES(@nickname, @sheet, @cell, @updated_at)
      ON CONFLICT(nickname) DO UPDATE SET
        sheet=excluded.sheet, cell=excluded.cell, updated_at=excluded.updated_at
    `),
    presenceListLive: db.prepare(`
      SELECT nickname, sheet, cell, updated_at
      FROM admin._presence
      WHERE updated_at >= @since
      ORDER BY updated_at DESC
    `),
    presenceCleanup: db.prepare(`DELETE FROM admin._presence WHERE updated_at < @cutoff`),

    lockAcquire: db.prepare(`
      INSERT INTO admin._locks(cell, by, updated_at)
      VALUES(@cell, @by, @updated_at)
      ON CONFLICT(cell) DO UPDATE SET by=excluded.by, updated_at=excluded.updated_at
    `),
    lockReleaseBy: db.prepare(`DELETE FROM admin._locks WHERE by=@by`),
    lockCleanup: db.prepare(`DELETE FROM admin._locks WHERE updated_at < @cutoff`),

    auditInsert: db.prepare(`
      INSERT INTO admin._audit_log(ts, user, table_name, row_key, column, old_value, new_value, row_version)
      VALUES(@ts, @user, @table_name, @row_key, @column, @old_value, @new_value, @row_version)
    `),
    auditSince: db.prepare(`
      SELECT ts, user, table_name, row_key, column, old_value, new_value, row_version
      FROM admin._audit_log
      WHERE row_version > @since
      ORDER BY row_version ASC
    `),

    // row_state
    rowStateUpsert: db.prepare(`
      INSERT INTO admin._row_state(table_name, row_key, row_version, ts, deleted)
      VALUES(@table_name, @row_key, @row_version, @ts, @deleted)
      ON CONFLICT(table_name, row_key) DO UPDATE SET
        row_version=excluded.row_version,
        ts=excluded.ts,
        deleted=excluded.deleted
    `),
    rowStateGetAll: db.prepare(`
      SELECT row_key, row_version, ts, deleted
      FROM admin._row_state WHERE table_name=@table
      ORDER BY row_key
    `),
    rowStateGetKeys: (count: number) => db.prepare(`
      SELECT row_key, row_version, ts, deleted
      FROM admin._row_state
      WHERE table_name=@table AND row_key IN (${Array(count).fill('?').join(',')})
    `),

    selectPk: (table: string) => {
      const rows = db.prepare(`PRAGMA table_info(${escapeIdent(table)})`).all() as Array<{ name: string; pk: number }>;
      return rows.find(c => (c.pk | 0) > 0)?.name ?? 'id';
    },
    tableInfo: (table: string) => {
      return db.prepare(`PRAGMA table_info(${escapeIdent(table)})`).all() as Array<{
        name: string; type: string | null; notnull: number; pk: number;
      }>;
    },
    selectRowByPk: (table: string, pkName: string, id: string | number) => {
      return db.prepare(`SELECT * FROM ${escapeIdent(table)} WHERE ${escapeIdent(pkName)}=@id LIMIT 1`).get({ id });
    },
  };

  const bundle: DBBundle = { project, db, stmts };
  dbCache.set(project, bundle);
  return bundle;
}

function closeAll() {
  for (const [, b] of dbCache) { try { b.db.close(); } catch { } }
  dbCache.clear();
}

function nextRowVersion(bundle: DBBundle): number {
  const cur = bundle.stmts.selectMaxVersion.get() as { v: number } | undefined;
  const next = ((cur?.v ?? 0) | 0) + 1;
  bundle.stmts.setMetaVersion.run({ v: String(next) });
  return next;
}

// per-table max map
function computeMaxByTable(bundle: DBBundle): Record<string, number> {
  const rows = bundle.stmts.selectMaxByTable.all() as Array<{ t: string; v: number }>;
  const m: Record<string, number> = {};
  for (const r of rows) if (r?.t) m[r.t] = (r?.v ?? 0) | 0;
  return m;
}

// schema hash for client full-pull gating
function computeSchemaHash(bundle: DBBundle): string {
  const tables = bundle.db.prepare(`
    SELECT name FROM sqlite_master
    WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_%'
    ORDER BY name
  `).all() as Array<{ name: string }>;
  const obj: Record<string, any> = {};
  for (const t of tables) {
    const cols = bundle.stmts.tableInfo(t.name).map(c => ({
      name: c.name,
      type: (c.type ?? '').toUpperCase(),
      notnull: (c.notnull | 0) === 1,
      pk: (c.pk | 0) === 1,
    }));
    obj[t.name] = cols;
  }
  const json = JSON.stringify(obj);
  return crypto.createHash('sha1').update(json).digest('hex');
}

// 🔔 테이블 연산 후 강제 버전 증가 + 브로드캐스트
function bumpAndBroadcast(bundle: DBBundle) {
  const rv = nextRowVersion(bundle);
  // 이벤트가 없어도 max_row_version이 증가했음을 알리기 위해 publish
  publishEvents(bundle, Math.max(0, rv - BROADCAST_BACKSCAN)).catch(() => { });
}

// ────────────────────────────────────────────────────────────
const RESERVED_MAIN = new Set(['id']); // id는 서버가 관리

function ensureColumns(bundle: DBBundle, table: string, columns: string[]) {
  if (false) {
    if (!columns.length) return;
    const info = bundle.stmts.tableInfo(table);
    const existing = new Set(info.map(c => c.name));
    const toAdd = columns.filter(c => c && !existing.has(c) && !RESERVED_MAIN.has(c));
    for (const name of toAdd) bundle.db.exec(`ALTER TABLE ${escapeIdent(table)} ADD COLUMN ${escapeIdent(name)} TEXT`);
  }
}

/** (더 이상 upsert 경로에서 호출하지 않음) */
function ensureTable(_bundle: DBBundle, _table: string, _key: string) {
  // 유지: createTable 변이가 명시적으로 생성 담당
}

// ────────────────────────────────────────────────────────────
// GraphQL Schema
// ────────────────────────────────────────────────────────────
const typeDefs = /* GraphQL */ `
  scalar JSON

  type Patch {
    table: String!
    row_key: String!
    row_version: Int!
    updated_at: Float!
    deleted: Int!
    cells: JSON!
  }

  type RowsResult {
    max_row_version: Int!
    max_by_table: JSON
    patches: [Patch!]!
  }

  type AssignedId {
    table: String!
    temp_row_key: String
    new_id: String!
  }

  type Conflict {
    table: String!
    row_key: String!
    column: String!
    message: String
    server_version: Int
    local_version: Int
  }

  type UpsertResult {
    max_row_version: Int!
    max_by_table: JSON
    errors: [String!]
    conflicts: [Conflict!]
    assigned: [AssignedId!]
  }

  type PresenceItem {
    nickname: String!
    sheet: String
    cell: String
    updated_at: Float
  }

  type ColumnInfo {
    name: String!
    type: String!
    notnull: Boolean!
    pk: Boolean!
  }

  type Ok { ok: Boolean!, error: String }

  type Audit {
    ts: Float!
    user: String!
    table: String!
    row_key: String!
    column: String
    old_value: String
    new_value: String
    row_version: Int!
  }

  type RowState {
    row_key: String!
    row_version: Int!
    updated_at: Float!
    deleted: Int!
  }

  # ── NEW: normalized snapshot for client (id + row_version + deleted + cells)
  type RowSnapshotV2 {
    id: String!
    row_version: Int!
    deleted: Int!
    cells: JSON!
  }

  input CellEditInput {
    table: String!
    row_key: String!
    column: String!
    value: String
  }

  input ColumnDefInput {
    name: String!
    type: String
    notNull: Boolean
    check: String
  }

  input RenameDefInput {
    from: String!
    to: String!
  }

  input AlterDefInput {
    name: String!
    toType: String
    toNotNull: Boolean
    toCheck: String
  }

  type Query {
    ping: Float!
    rows(since_version: Int, table: String, project: String): RowsResult!
    rowsSnapshot(table: String!, include_deleted: Boolean, project: String): [JSON!]!
    # ── NEW
    rowsSnapshotV2(table: String!, include_deleted: Boolean, project: String): [RowSnapshotV2!]!
    rowState(table: String!, keys: [String!], project: String): [RowState!]!
    meta(project: String): JSON
    audit_log(since_version: Int, project: String): [Audit!]!
    presence(project: String): [PresenceItem!]!
    tableColumns(table: String!, project: String): [ColumnInfo!]!
    exportDatabase(project: String): String
    health: String!
  }

  type Mutation {
    upsertCells(cells: [CellEditInput!]!, project: String): UpsertResult!
    upsertRows(table: String!, rows: [JSON!]!, project: String): UpsertResult!
    deleteRows(table: String!, keys: [String!]!, hard: Boolean, project: String): Ok!
    createTable(table: String!, key: String!, project: String): Ok!
    addColumns(table: String!, columns: [ColumnDefInput!]!, project: String): Ok!
    dropColumns(table: String!, names: [String!]!, project: String): Ok!
    renameColumns(table: String!, renames: [RenameDefInput!]!, project: String): Ok!
    alterColumns(table: String!, alters: [AlterDefInput!]!, project: String): Ok!
    presenceTouch(nickname: String!, sheet: String, cell: String, project: String): Ok!
    acquireLock(cell: String!, by: String!, project: String): Ok!
    releaseLocksBy(by: String!, project: String): Ok!
    rebuildRowState(table: String, project: String): Ok!

    dropTable(name: String!, project: String): Ok!
    renameTable(old: String!, fresh: String!, project: String): Ok!
  }

  type Subscription {
    events(since_version: Int, project: String): RowsResult!
  }
`;

// ────────────────────────────────────────────────────────────
// PubSub
// ────────────────────────────────────────────────────────────
type PatchT = { table: string; row_key: string; row_version: number; updated_at: number; deleted: number; cells: Record<string, unknown> };
type RowsResultT = { max_row_version: number; max_by_table: Record<string, number>; patches: PatchT[] };

const pubsub = createPubSub<{ 'rows-events': [RowsResultT] }>();

async function publishEvents(bundle: DBBundle, since: number) {
  const rows = bundle.stmts.selectEventsSince.all({ since }) as Array<{
    row_version: number; ts: number; table_name: string; row_key: string; deleted: number; cells: string;
  }>;
  const patches: PatchT[] = rows.map(r => ({
    table: r.table_name,
    row_key: r.row_key,
    row_version: r.row_version,
    updated_at: r.ts,
    deleted: r.deleted | 0,
    cells: JSON.parse(r.cells || '{}'),
  }));
  const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
  const maxRow = (mv?.v ?? 0) | 0;
  const maxByTable = computeMaxByTable(bundle);
  await pubsub.publish('rows-events', { max_row_version: maxRow, max_by_table: maxByTable, patches });
}

// ────────────────────────────────────────────────────────────
// Resolvers
// ────────────────────────────────────────────────────────────
const resolvers = {
  JSON: GraphQLJSON,

  Query: {
    ping: () => nowMs(),

    rows: (_: unknown, args: { since_version?: number; table?: string; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const since = capInt32(Number(args.since_version ?? 0));
      const list = bundle.stmts.selectEventsSince.all({ since }) as Array<{
        row_version: number; ts: number; table_name: string; row_key: string; deleted: number; cells: string;
      }>;
      const patches: PatchT[] = list
        .filter(r => (args.table ? r.table_name === args.table : true))
        .map(r => ({
          table: r.table_name, row_key: r.row_key, row_version: r.row_version,
          updated_at: r.ts, deleted: r.deleted | 0, cells: JSON.parse(r.cells || '{}'),
        }));
      const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
      const max = (mv?.v ?? 0) | 0;
      const maxByTable = computeMaxByTable(bundle);
      return { max_row_version: max, max_by_table: maxByTable, patches };
    },

    rowsSnapshot: (_: unknown, args: { table: string; include_deleted?: boolean; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (info.length == 0) return [];
      const pk = info.find(c => (c.pk | 0) > 0)?.name ?? 'id';
      const whereDel = args.include_deleted ? '' : `AND rs.deleted=0`;
      const sql = `
        SELECT m.*, rs.row_version, rs.ts AS updated_at, rs.deleted
        FROM ${escapeIdent(args.table)} m
        LEFT JOIN admin._row_state rs
          ON rs.table_name=@t AND rs.row_key = m.${escapeIdent(pk)}
        WHERE 1=1 ${whereDel}
        ORDER BY m.${escapeIdent(pk)}
      `;
      return bundle.db.prepare(sql).all({ t: args.table }) as any[];
    },

    // ── NEW: normalized snapshot result for client (cells map)
    rowsSnapshotV2: (_: unknown, args: { table: string; include_deleted?: boolean; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (info.length === 0) return [];
      const pk = info.find(c => (c.pk | 0) > 0)?.name ?? 'id';
      const cols = info.map(c => c.name);
      const colList = cols.map(escapeIdent).join(', ');
      const whereDel = args.include_deleted ? '' : `WHERE COALESCE(rs.deleted,0)=0`;
      const sql = `
        SELECT ${colList},
               COALESCE(rs.row_version, 0) AS row_version,
               COALESCE(rs.deleted, 0)      AS deleted
        FROM ${escapeIdent(args.table)} m
        LEFT JOIN admin._row_state rs
          ON rs.table_name=@t AND rs.row_key = m.${escapeIdent(pk)}
        ${whereDel}
        ORDER BY m.${escapeIdent(pk)}
      `;
      const rows = bundle.db.prepare(sql).all({ t: args.table }) as Array<Record<string, any>>;
      return rows.map(r => {
        const id = String(r[pk]);
        const row_version = (r.row_version ?? 0) | 0;
        const deleted = (r.deleted ?? 0) | 0;
        const cells: Record<string, unknown> = {};
        for (const c of cols) {
          if (c === pk) continue;
          cells[c] = r[c] ?? null;
        }
        return { id, row_version, deleted, cells };
      });
    },

    rowState: (_: unknown, args: { table: string; keys?: string[]; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      if (!args.keys || args.keys.length === 0) {
        const all = bundle.stmts.rowStateGetAll.all({ table: args.table }) as Array<{ row_key: string; row_version: number; ts: number; deleted: number }>;
        return all.map(r => ({ row_key: r.row_key, row_version: r.row_version | 0, updated_at: r.ts, deleted: r.deleted | 0 }));
      } else {
        const stmt = bundle.stmts.rowStateGetKeys(args.keys.length);
        const list = stmt.all(args.table, ...args.keys) as Array<{ row_key: string; row_version: number; ts: number; deleted: number }>;
        return list.map(r => ({ row_key: r.row_key, row_version: r.row_version | 0, updated_at: r.ts, deleted: r.deleted | 0 }));
      }
    },

    meta: (_: unknown, args: { project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
      const tables = bundle.db
        .prepare(`
          SELECT name FROM sqlite_master
          WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_%'
          ORDER BY name`)
        .all() as Array<{ name: string }>;
      const schema = tables.map(t => {
        const info = bundle.stmts.tableInfo(t.name);
        const pk = info.find(c => (c.pk | 0) > 0)?.name ?? 'id';
        return { table_name: t.name, key_column: pk };
      });
      const max = (mv?.v ?? 0) | 0;
      const schema_hash = computeSchemaHash(bundle);
      return { meta: { max_row_version: String(max), schema_hash }, schema };
    },

    audit_log: (_: unknown, args: { since_version?: number; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const since = capInt32(Number(args.since_version ?? 0));
      const rows = bundle.stmts.auditSince.all({ since }) as Array<{
        ts: number; user: string; table_name: string; row_key: string; column: string | null;
        old_value: string | null; new_value: string | null; row_version: number;
      }>;
      return rows.map(r => ({
        ts: r.ts, user: r.user, table: r.table_name, row_key: r.row_key,
        column: r.column, old_value: r.old_value, new_value: r.new_value,
        row_version: r.row_version | 0,
      }));
    },

    presence: (_: unknown, args: { project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const since = nowMs() - PRESENCE_TTL_MS;
      const rows = bundle.stmts.presenceListLive.all({ since }) as Array<{
        nickname: string; sheet: string | null; cell: string | null; updated_at: number;
      }>;
      return rows.map(r => ({ nickname: r.nickname, sheet: r.sheet, cell: r.cell, updated_at: r.updated_at }));
    },

    tableColumns: (_: unknown, args: { table: string; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      return info.map(c => ({ name: c.name, type: c.type ?? '', notnull: !!(c.notnull | 0), pk: !!(c.pk | 0) }));
    },

    exportDatabase: (_: unknown, args: { project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const buf = fs.readFileSync(dataPath(bundle.project));
      return buf.toString('base64');
    },

    health: () => 'ok',
  },

  Mutation: {
    presenceTouch: (_: unknown, args: { nickname: string; sheet?: string; cell?: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      bundle.stmts.presenceUpsert.run({
        nickname: args.nickname, sheet: args.sheet ?? null, cell: args.cell ?? null, updated_at: nowMs(),
      });
      return { ok: true };
    },

    acquireLock: (_: unknown, args: { cell: string; by: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      bundle.stmts.lockAcquire.run({ cell: args.cell, by: args.by, updated_at: nowMs() });
      return { ok: true };
    },

    releaseLocksBy: (_: unknown, args: { by: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      bundle.stmts.lockReleaseBy.run({ by: args.by });
      return { ok: true };
    },

    createTable: (_: unknown, args: { table: string; key: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      if (args.key === 'id') {
        bundle.db.exec(`
          CREATE TABLE IF NOT EXISTS ${escapeIdent(args.table)} (
            id INTEGER PRIMARY KEY
          )`);
      } else {
        bundle.db.exec(`
          CREATE TABLE IF NOT EXISTS ${escapeIdent(args.table)} (
            ${escapeIdent(args.key)} TEXT PRIMARY KEY
          )`);
      }
      bumpAndBroadcast(bundle);
      return { ok: true };
    },

    addColumns: (_: unknown, args: { table: string; columns: Array<{ name: string; type?: string; notNull?: boolean; check?: string }>; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      const cols = args.columns.map(c => ({
        name: c.name,
        type: sqlType(c.type),
        check: (c.check ?? '').trim(),
      }));
      const exists = bundle.stmts.tableInfo(args.table).map(x => x.name);
      const existSet = new Set(exists);

      const tx = bundle.db.transaction(() => {
        for (const c of cols) {
          if (!c.name || RESERVED_MAIN.has(c.name) || existSet.has(c.name)) continue;
          let ddl = `ALTER TABLE ${escapeIdent(args.table)} ADD COLUMN ${escapeIdent(c.name)} ${c.type}`;
          if (c.check) ddl += ` CHECK(${c.check})`;
          bundle.db.exec(ddl);
          existSet.add(c.name);
        }
      });
      tx();
      bumpAndBroadcast(bundle);
      return { ok: true };
    },

    dropColumns: (_: unknown, args: { table: string; names: string[]; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (!info.length) return { ok: true };
      const pk = info.find(c => (c.pk | 0) > 0)?.name ?? 'id';
      const targets = (args.names ?? []).filter(n => n && n !== pk && !RESERVED_MAIN.has(n));
      if (!targets.length) return { ok: true };

      let allOk = true;
      for (const n of targets) {
        try { bundle.db.exec(`ALTER TABLE ${escapeIdent(args.table)} DROP COLUMN ${escapeIdent(n)}`); }
        catch { allOk = false; break; }
      }
      if (allOk) { bumpAndBroadcast(bundle); return { ok: true }; }

      const cols = bundle.stmts.tableInfo(args.table);
      const kept = cols.filter(c => !targets.includes(c.name));
      const def = kept.map(c => {
        const typ = c.type ? ` ${c.type}` : '';
        const nn = (c.notnull | 0) ? ' NOT NULL' : '';
        const pkd = (c.pk | 0) ? ' PRIMARY KEY' : '';
        return `${escapeIdent(c.name)}${typ}${nn}${pkd}`;
      }).join(', ');
      const tmp = `_tmp_${Date.now().toString(36)}`;
      const colList = kept.map(c => escapeIdent(c.name)).join(', ');

      const tx = bundle.db.transaction(() => {
        bundle.db.exec(`CREATE TABLE ${escapeIdent(tmp)} (${def})`);
        bundle.db.exec(`INSERT INTO ${escapeIdent(tmp)} (${colList}) SELECT ${colList} FROM ${escapeIdent(args.table)}`);
        bundle.db.exec(`DROP TABLE ${escapeIdent(args.table)}`);
        bundle.db.exec(`ALTER TABLE ${escapeIdent(tmp)} RENAME TO ${escapeIdent(args.table)}`);
      });
      tx();
      bumpAndBroadcast(bundle);
      return { ok: true };
    },

    renameColumns: (_: unknown, args: { table: string; renames: Array<{ from: string; to: string }>; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (info.length === 0) return { ok: true };

      const reserved = new Set(['row_version', 'updated_at', 'deleted']);
      const pk = info.find(c => (c.pk | 0) > 0)?.name;
      const exists = new Set(info.map(c => c.name));

      const tx = bundle.db.transaction(() => {
        for (const r of args.renames) {
          const from = (r?.from ?? '').trim();
          const to = (r?.to ?? '').trim();
          if (!from || !to) continue;
          if (from === to) continue;
          if (pk && from === pk) continue;
          if (reserved.has(from)) continue;
          if (exists.has(to)) continue;
          if (RESERVED_MAIN.has(to)) continue;

          const sql = `ALTER TABLE ${escapeIdent(args.table)} RENAME COLUMN ${escapeIdent(from)} TO ${escapeIdent(to)}`;
          bundle.db.exec(sql);
          exists.delete(from);
          exists.add(to);
        }
      });
      tx();
      bumpAndBroadcast(bundle);
      return { ok: true };
    },

    alterColumns: (_: unknown, args: { table: string; alters: Array<{ name: string; toType?: string | null; toNotNull?: boolean | null; toCheck?: string | null }>; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (info.length === 0) return { ok: true };

      const wants = new Map<string, { toType?: string | null; toNotNull?: boolean | null; toCheck?: string | null }>();
      for (const a of args.alters ?? []) {
        if (!a?.name) continue;
        wants.set(a.name, { toType: (a.toType ?? null), toNotNull: a.toNotNull ?? null, toCheck: a.toCheck ?? null });
      }
      if (wants.size === 0) return { ok: true };

      rebuildTableWithAlters(bundle, args.table, info as any, wants);
      bumpAndBroadcast(bundle);
      return { ok: true };
    },

    deleteRows: (_: unknown, args: { table: string; keys: string[]; hard?: boolean; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (info.length === 0) return { ok: true };
      const pk = info.find(c => (c.pk | 0) > 0)?.name ?? 'id';

      const tx = bundle.db.transaction(() => {
        for (const id of args.keys) {
          const rv = nextRowVersion(bundle);
          const ts = nowMs();
          bundle.db.prepare(`DELETE FROM ${escapeIdent(args.table)} WHERE ${escapeIdent(pk)}=@id`).run({ id });
          bundle.stmts.insertEvent.run({
            row_version: rv, ts, table_name: args.table, row_key: String(id), deleted: 1, cells: JSON.stringify({}),
          });
          bundle.stmts.rowStateUpsert.run({
            table_name: args.table, row_key: String(id), row_version: rv, ts, deleted: 1,
          });
          bundle.stmts.auditInsert.run({
            ts, user: 'excel', table_name: args.table, row_key: String(id),
            column: 'deleted', old_value: '0', new_value: args.hard ? 'HARD_DELETE' : '1', row_version: rv,
          });
        }
      });
      tx();

      const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
      const maxRow = (mv?.v ?? 0) | 0;
      const maxByTable = computeMaxByTable(bundle);
      publishEvents(bundle, Math.max(0, maxRow - BROADCAST_BACKSCAN)).catch(() => { });
      return { ok: true };
    },

    // === drop/rename table (project 인자 추가) ===
    dropTable: (_: unknown, args: { name: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      if (!tableExists(bundle, args.name)) return { ok: true };
      try {
        bundle.db.exec('BEGIN IMMEDIATE;');
        bundle.db.exec(`DROP TABLE ${escapeIdent(args.name)}`);
        // 행정 테이블 정리(고아 데이터 방지)
        bundle.db.prepare(`DELETE FROM admin._row_state   WHERE table_name=@t`).run({ t: args.name });
        bundle.db.prepare(`DELETE FROM admin._events     WHERE table_name=@t`).run({ t: args.name });
        bundle.db.prepare(`DELETE FROM admin._audit_log  WHERE table_name=@t`).run({ t: args.name });
        bundle.db.exec('COMMIT;');
        bumpAndBroadcast(bundle);
        return { ok: true };
      } catch (e: any) {
        try { bundle.db.exec('ROLLBACK;'); } catch { }
        console.error('dropTable failed:', e);
        return { ok: false, error: String(e?.message ?? e) };
      }
    },

    renameTable: (_: unknown, args: { old: string; fresh: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      const src = (args.old ?? '').trim();
      const dst = (args.fresh ?? '').trim();

      if (!src || !dst) return { ok: false, error: 'invalid_args' };
      if (src === dst) return { ok: true };
      if (!tableExists(bundle, src)) return { ok: false, error: `source_not_found:${src}` };

      // dst 처리: 존재하면 (1) 비어 있고 (2) 스키마 호환일 때만 삭제 후 진행
      if (tableExists(bundle, dst)) {
        const dstCount = tableRowCount(bundle, dst);
        if (dstCount > 0) return { ok: false, error: `dest_exists_nonempty:${dst}` };
        if (!schemaCompatible(bundle, src, dst)) return { ok: false, error: `dest_schema_mismatch:${dst}` };
      }

      try {
        bundle.db.exec('BEGIN IMMEDIATE;');
        if (tableExists(bundle, dst)) {
          bundle.db.exec(`DROP TABLE ${escapeIdent(dst)}`);
        }
        bundle.db.exec(`ALTER TABLE ${escapeIdent(src)} RENAME TO ${escapeIdent(dst)}`);
        bundle.db.prepare(`UPDATE admin._row_state SET table_name=@dst WHERE table_name=@src`).run({ src, dst });
        // 이벤트/감사로그는 과거 히스토리이므로 table_name은 유지(원한다면 아래 주석 해제로 리라이트 가능)
        // bundle.db.prepare(`UPDATE admin._events SET table_name=@dst WHERE table_name=@src`).run({ src, dst });
        // bundle.db.prepare(`UPDATE admin._audit_log SET table_name=@dst WHERE table_name=@src`).run({ src, dst });
        bundle.db.exec('COMMIT;');

        bumpAndBroadcast(bundle);
        return { ok: true };
      } catch (e: any) {
        try { bundle.db.exec('ROLLBACK;'); } catch { }
        console.error('renameTable failed:', e);
        return { ok: false, error: String(e?.message ?? e) };
      }
    },

    // === upsertCells (자동 생성 금지) ===
    upsertCells: (_: unknown, args: { cells: Array<{ table: string; row_key: string; column: string; value?: string | null }>; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      if (READONLY) {
        const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
        return { max_row_version: (mv?.v ?? 0) | 0, max_by_table: computeMaxByTable(bundle), errors: ['READONLY'], conflicts: [], assigned: [] };
      }

      const errors: string[] = [];
      const tables = new Set(args.cells.map(e => e.table));
      const existing = new Set<string>();
      for (const t of tables) {
        const info = bundle.stmts.tableInfo(t);
        if (info.length === 0) { errors.push(`table_not_found:${t}`); continue; }
        existing.add(t);
      }

      const perTable = new Map<string, Set<string>>();
      for (const e of args.cells) {
        if (!existing.has(e.table)) continue;
        const key = e.table;
        if (!perTable.has(key)) perTable.set(key, new Set());
        if (e.column) perTable.get(key)!.add(e.column);
      }
      for (const [table, set] of perTable) ensureColumns(bundle, table, Array.from(set));

      type Edit = { column: string; value: any };
      type Group = { table: string; row_key: string | null; tempKey?: string | null; edits: Edit[] };

      const groups = new Map<string, Group>();
      function isNewKey(k: string | null | undefined): boolean {
        if (k == null) return true; const s = String(k).trim();
        if (s === '' || s === '0' || /^-\d+$/.test(s)) return true;
        return false;
      }

      for (const c of args.cells) {
        if (!c.table || !c.column) continue;
        if (!existing.has(c.table)) continue;
        const newRow = isNewKey(c.row_key);
        const key = `${c.table}::${newRow ? 'NEW' : c.row_key}`;
        const g = groups.get(key) ?? { table: c.table, row_key: newRow ? null : c.row_key, tempKey: newRow ? (c.row_key ?? '') : undefined, edits: [] };
        g.edits.push({ column: c.column, value: c.value ?? null });
        groups.set(key, g);
      }

      const assigned: Array<{ table: string; temp_row_key: String | null; new_id: string }> = [] as any;

      const tx = bundle.db.transaction(() => {
        for (const [, g] of groups) {
          const info = bundle.stmts.tableInfo(g.table);
          if (info.length === 0) { errors.push(`table ${g.table} not found`); continue; }
          const pk = info.find(c => (c.pk | 0) > 0)?.name ?? 'id';
          const pkType = (info.find(c => (c.pk | 0) > 0)?.type || '').toUpperCase();

          const colSet = new Set(info.map(x => x.name));
          const cols = Array.from(new Set(g.edits.map(e => e.column))).filter(c => c && colSet.has(c) && c !== pk);
          const kv: Record<string, any> = {};
          for (const e of g.edits) if (cols.includes(e.column)) kv[e.column] = e.value;

          const hasRealEdit = cols.some(c => { const v = kv[c]; return v != null && String(v).length > 0; });

          const rv = nextRowVersion(bundle);
          const ts = nowMs();

          if (g.row_key == null) {
            if (!(pk === 'id' && (pkType === '' || pkType === 'INTEGER'))) {
              errors.push(`table ${g.table} has non-integer primary key; cannot auto-assign`);
              continue;
            }
            const infoIns = bundle.db.prepare(`INSERT INTO ${escapeIdent(g.table)} DEFAULT VALUES`).run();
            const newId = Number(infoIns.lastInsertRowid);
            if (hasRealEdit && cols.length > 0) {
              const sets = cols.map(c => `${escapeIdent(c)}=@${c}`).join(', ');
              const param = { ...kv, id: newId };
              bundle.db.prepare(`UPDATE ${escapeIdent(g.table)} SET ${sets} WHERE id=@id`).run(param);
            }
            bundle.stmts.auditInsert.run({
              ts, user: 'excel', table_name: g.table, row_key: String(newId),
              column: hasRealEdit ? '(new)' : '(alloc)', old_value: null, new_value: null, row_version: rv,
            });
            bundle.stmts.insertEvent.run({
              row_version: rv, ts, table_name: g.table, row_key: String(newId), deleted: 0,
              cells: JSON.stringify(hasRealEdit ? kv : {}),
            });
            bundle.stmts.rowStateUpsert.run({
              table_name: g.table, row_key: String(newId), row_version: rv, ts, deleted: 0,
            });
            assigned.push({ table: g.table, temp_row_key: g.tempKey ?? null, new_id: String(newId) });
            if (!hasRealEdit) continue;
          } else {
            const before = bundle.stmts.selectRowByPk(g.table, pk, g.row_key) ?? null;
            if (before) {
              if (cols.length > 0) {
                const sets = cols.map(c => `${escapeIdent(c)}=@${c}`).join(', ');
                const param = { ...kv, id: g.row_key };
                bundle.db.prepare(`UPDATE ${escapeIdent(g.table)} SET ${sets} WHERE ${escapeIdent(pk)}=@id`).run(param);
              }
            } else {
              const allCols = [pk, ...cols];
              const placeholders = allCols.map(c => `@${c}`).join(', ');
              const p: any = { [pk]: g.row_key };
              for (const c of cols) p[c] = kv[c];
              bundle.db.prepare(`INSERT INTO ${escapeIdent(g.table)}(${allCols.map(escapeIdent).join(', ')}) VALUES(${placeholders})`).run(p);
            }
            for (const c of cols) {
              const oldVal = before ? (before[c] != null ? String(before[c]) : null) : null;
              const newVal = kv[c] != null ? String(kv[c]) : null;
              bundle.stmts.auditInsert.run({
                ts, user: 'excel', table_name: g.table, row_key: String(g.row_key),
                column: c, old_value: oldVal, new_value: newVal, row_version: rv,
              });
            }
            bundle.stmts.insertEvent.run({
              row_version: rv, ts, table_name: g.table, row_key: String(g.row_key), deleted: 0, cells: JSON.stringify(kv),
            });
            bundle.stmts.rowStateUpsert.run({
              table_name: g.table, row_key: String(g.row_key), row_version: rv, ts, deleted: 0,
            });
          }
        }
      });

      try { tx(); } catch (e: any) { errors.push(String(e?.message ?? e)); }

      const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
      const maxRow = (mv?.v ?? 0) | 0;
      const maxByTable = computeMaxByTable(bundle);
      publishEvents(bundle, Math.max(0, maxRow - BROADCAST_BACKSCAN)).catch(() => { });
      return { max_row_version: maxRow, max_by_table: maxByTable, errors: errors.length ? errors : null, conflicts: [], assigned };
    },

    // === upsertRows (자동 생성 금지) ===
    upsertRows: (_: unknown, args: { table: string; rows: Array<Record<string, any>>; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      if (READONLY) {
        const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
        return { max_row_version: (mv?.v ?? 0) | 0, max_by_table: computeMaxByTable(bundle), errors: ['READONLY'], conflicts: [], assigned: [] };
      }

      const info0 = bundle.stmts.tableInfo(args.table);
      if (info0.length === 0) {
        const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
        return { max_row_version: (mv?.v ?? 0) | 0, max_by_table: computeMaxByTable(bundle), errors: [`table_not_found:${args.table}`], conflicts: [], assigned: [] };
      }

      const keys = new Set<string>();
      for (const r of args.rows) for (const k of Object.keys(r)) if (k) keys.add(k);
      const pk = info0.find(c => (c.pk | 0) > 0)?.name ?? 'id';
      keys.delete(pk);
      keys.delete('__row');
      ensureColumns(bundle, args.table, Array.from(keys));

      const errors: string[] = [];
      const assigned: Array<{ table: string; temp_row_key: string | null; new_id: string }> = [];

      const tx2 = bundle.db.transaction(() => {
        const info2 = bundle.stmts.tableInfo(args.table);
        const colSet = new Set(info2.map(x => x.name));
        const pkType = (info2.find(c => (c.pk | 0) > 0)?.type || '').toUpperCase();

        for (const row of args.rows) {
          const clientRow: number | null = Number.isFinite(+row['__row']) ? (+row['__row'] | 0) : null;
          const hasPk = row.hasOwnProperty(pk) && String(row[pk] ?? '').trim() !== '';
          const cols = Object.keys(row).filter(c => c !== pk && c !== '__row' && colSet.has(c));
          const kv: Record<string, any> = {};
          for (const c of cols) kv[c] = row[c];

          const hasAnyUserValue = cols.some(c => { const v = kv[c]; return v != null && String(v).length > 0; });

          const rv = nextRowVersion(bundle);
          const ts = nowMs();

          if (!hasPk) {
            if (!(pk === 'id' && (pkType === '' || pkType === 'INTEGER'))) {
              errors.push(`upsertRows: table ${args.table} has non-integer PK; cannot auto-assign for rows without PK`);
              continue;
            }
            const infoIns = bundle.db.prepare(`INSERT INTO ${escapeIdent(args.table)} DEFAULT VALUES`).run();
            const newId = Number(infoIns.lastInsertRowid);
            if (hasAnyUserValue && cols.length > 0) {
              const sets = cols.map(c => `${escapeIdent(c)}=@${c}`).join(', ');
              const param = { ...kv, id: newId };
              bundle.db.prepare(`UPDATE ${escapeIdent(args.table)} SET ${sets} WHERE id=@id`).run(param);
            }
            bundle.stmts.auditInsert.run({
              ts, user: 'excel', table_name: args.table, row_key: String(newId),
              column: hasAnyUserValue ? '(new)' : '(alloc)', old_value: null, new_value: null, row_version: rv,
            });
            bundle.stmts.insertEvent.run({
              row_version: rv, ts, table_name: args.table, row_key: String(newId), deleted: 0,
              cells: JSON.stringify(hasAnyUserValue ? kv : {}),
            });
            bundle.stmts.rowStateUpsert.run({
              table_name: args.table, row_key: String(newId), row_version: rv, ts, deleted: 0,
            });
            assigned.push({ table: args.table, temp_row_key: clientRow != null ? String(clientRow) : null, new_id: String(newId) });
          } else {
            const row_key = row[pk];
            const before = bundle.stmts.selectRowByPk(args.table, pk, row_key) ?? null;

            if (before) {
              if (cols.length > 0) {
                const sets = cols.map(c => `${escapeIdent(c)}=@${c}`);
                bundle.db.prepare(`UPDATE ${escapeIdent(args.table)} SET ${sets.join(', ')} WHERE ${escapeIdent(pk)}=@id`).run({ ...kv, id: row_key });
              }
            } else {
              const allCols = [pk, ...cols];
              const placeholders = allCols.map(c => `@${c}`).join(', ');
              const p: any = { [pk]: row_key };
              for (const c of cols) p[c] = kv[c];
              bundle.db.prepare(`INSERT INTO ${escapeIdent(args.table)}(${allCols.map(escapeIdent).join(', ')}) VALUES(${placeholders})`).run(p);
            }

            for (const c of cols) {
              const oldVal = before ? (before[c] != null ? String(before[c]) : null) : null;
              const newVal = kv[c] != null ? String(kv[c]) : null;
              bundle.stmts.auditInsert.run({
                ts, user: 'excel', table_name: args.table, row_key: String(row_key),
                column: c, old_value: oldVal, new_value: newVal, row_version: rv,
              });
            }

            bundle.stmts.insertEvent.run({
              row_version: rv, ts, table_name: args.table, row_key: String(row_key), deleted: 0, cells: JSON.stringify(kv),
            });
            bundle.stmts.rowStateUpsert.run({
              table_name: args.table, row_key: String(row_key), row_version: rv, ts, deleted: 0,
            });
          }
        }
      });

      try { tx2(); } catch (e: any) { errors.push(String(e?.message ?? e)); }

      const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
      const maxRow = (mv?.v ?? 0) | 0;
      const maxByTable = computeMaxByTable(bundle);
      publishEvents(bundle, Math.max(0, maxRow - BROADCAST_BACKSCAN)).catch(() => { });
      return { max_row_version: maxRow, max_by_table: maxByTable, errors: errors.length ? errors : null, conflicts: [], assigned };
    },

    rebuildRowState: (_: unknown, args: { table?: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);

      const tx = bundle.db.transaction(() => {
        if (args.table) {
          bundle.db.prepare(`DELETE FROM admin._row_state WHERE table_name=@t`).run({ t: args.table });
          const cur = bundle.db.prepare(`
            SELECT table_name, row_key,
                   MAX(row_version) AS row_version,
                   MAX(ts) AS ts,
                   (SELECT deleted FROM admin._events e2
                      WHERE e2.table_name=e1.table_name AND e2.row_key=e1.row_key
                      ORDER BY row_version DESC LIMIT 1) AS deleted
            FROM admin._events e1
            WHERE table_name=@t
            GROUP BY table_name, row_key
          `).all({ t: args.table }) as Array<{ table_name: string; row_key: string; row_version: number; ts: number; deleted: number }>;
          for (const r of cur) bundle.stmts.rowStateUpsert.run({ table_name: r.table_name, row_key: r.row_key, row_version: r.row_version, ts: r.ts, deleted: r.deleted | 0 });
        } else {
          bundle.db.exec(`DELETE FROM admin._row_state`);
          const cur = bundle.db.prepare(`
            SELECT table_name, row_key,
                   MAX(row_version) AS row_version,
                   MAX(ts) AS ts,
                   (SELECT deleted FROM admin._events e2
                      WHERE e2.table_name=e1.table_name AND e2.row_key=e1.row_key
                      ORDER BY row_version DESC LIMIT 1) AS deleted
            FROM admin._events e1
            GROUP BY table_name, row_key
          `).all() as Array<{ table_name: string; row_key: string; row_version: number; ts: number; deleted: number }>;
          for (const r of cur) bundle.stmts.rowStateUpsert.run({ table_name: r.table_name, row_key: r.row_key, row_version: r.row_version, ts: r.ts, deleted: r.deleted | 0 });
        }
      });
      tx();
      bumpAndBroadcast(bundle);
      return { ok: true };
    },
  },

  Subscription: {
    events: {
      subscribe: async function* (_: unknown, args: { since_version?: number; project?: string }, ctx: any) {
        const bundle = bundleFrom(ctx, args.project);
        const since = capInt32(Number(args.since_version ?? 0));

        const list = bundle.stmts.selectEventsSince.all({ since }) as Array<{
          row_version: number; ts: number; table_name: string; row_key: string; deleted: number; cells: string;
        }>;
        const patches: PatchT[] = list.map(r => ({
          table: r.table_name,
          row_key: r.row_key,
          row_version: r.row_version,
          updated_at: r.ts,
          deleted: r.deleted | 0,
          cells: JSON.parse(r.cells || '{}'),
        }));
        const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
        const max = (mv?.v ?? 0) | 0;
        const maxByTable = computeMaxByTable(bundle);

        yield { max_row_version: max, max_by_table: maxByTable, patches };

        for await (const payload of pubsub.subscribe('rows-events')) {
          yield payload;
        }
      },
      resolve: (payload: RowsResultT) => payload,
    },
  },
};

// ────────────────────────────────────────────────────────────
// helpers for drop/rename
// ────────────────────────────────────────────────────────────
function tableExists(bundle: DBBundle, name: string): boolean {
  try {
    const row = bundle.db.prepare(
      `SELECT name FROM sqlite_master WHERE type='table' AND name=? LIMIT 1`
    ).get(name) as { name?: string } | undefined;
    return !!row;
  } catch {
    return false;
  }
}

function tableRowCount(bundle: DBBundle, name: string): number {
  try {
    const r = bundle.db.prepare(`SELECT COUNT(*) AS c FROM ${escapeIdent(name)}`).get() as { c?: number } | undefined;
    return (r?.c ?? 0) | 0;
  } catch { return 0; }
}

function tableSchemaSig(bundle: DBBundle, name: string): string {
  const info = bundle.stmts.tableInfo(name);
  return info.map(c => `${c.name}:${(c.type ?? '').toUpperCase()}:${c.pk ? 'PK' : ''}`).join('|');
}
function schemaCompatible(bundle: DBBundle, a: string, b: string): boolean {
  return tableSchemaSig(bundle, a) === tableSchemaSig(bundle, b);
}

// ────────────────────────────────────────────────────────────
// Server
// ────────────────────────────────────────────────────────────
const schema = createSchema({ typeDefs, resolvers });
const yoga = createYoga({ schema, logging: true, maskedErrors: false });
const httpServer = createServer(yoga);

// cleaners
const cleaners = new Set<NodeJS.Timeout>();
function startCleaners() {
  const t = setInterval(() => {
    for (const [, b] of dbCache) {
      try {
        const now = nowMs();
        b.stmts.presenceCleanup.run({ cutoff: now - PRESENCE_TTL_MS });
        b.stmts.lockCleanup.run({ cutoff: now - LOCK_TTL_MS });
      } catch { /* ignore */ }
    }
  }, CLEAN_INTERVAL_MS);
  cleaners.add(t);
}
function stopCleaners() { for (const t of cleaners) clearInterval(t); cleaners.clear(); }

httpServer.listen(PORT, () => {
  startCleaners();
  console.log(`${new Date().toISOString()} XQLite server ready on :${PORT} (data dir: ${DATA_DIR}) RO=${READONLY ? '1' : '0'}`);
});

// graceful shutdown
function shutdown(code = 0) {
  try { stopCleaners(); } catch { }
  try { httpServer.close(() => { }); } catch { }
  try { closeAll(); } catch { }
  setTimeout(() => process.exit(code), 200).unref();
}
process.on('SIGINT', () => { console.log('SIGINT'); shutdown(0); });
process.on('SIGTERM', () => { console.log('SIGTERM'); shutdown(0); });
process.on('uncaughtException', (err) => { console.error('[uncaughtException]', err?.stack || err); });
process.on('unhandledRejection', (reason) => { console.error('[unhandledRejection]', reason); });

// 프로덕션용 폴백: 스키마/인덱스/트리거/FK/DEFAULT까지 최대 보존
function rebuildTableWithAlters(
  bundle: DBBundle,
  table: string,
  curInfo: { cid?: number; name: string; type: string | null; notnull: number; dflt_value?: any; pk: number; hidden?: number }[],
  // eslint-disable-next-line @typescript-eslint/no-unused-vars
  wants: Map<string, { toType?: string | null; toNotNull?: boolean | null; toCheck?: string | null; }>
) {
  const db = bundle.db;
  const q = (sql: string) => db.prepare(sql);

  const readMaster = q(`SELECT sql FROM sqlite_master WHERE type='table' AND name=@t`).get({ t: table }) as { sql?: string } | undefined;
  const tblSql = (readMaster?.sql || '').trim();

  const hasAutoInc = /\bINTEGER\s+PRIMARY\s+KEY\s+AUTOINCREMENT\b/i.test(tblSql);
  const withoutRowid = /\bWITHOUT\s+ROWID\b/i.test(tblSql);

  const tableLevelConstraints = (() => {
    const m = tblSql.match(/\(([\s\S]+)\)\s*(?:WITHOUT\s+ROWID)?\s*;?$/i);
    if (!m) return '';
    const body = m[1];
    const parts = body.split(/,(?=(?:[^()"']|"[^"]*"|'[^']*')*$)/g).map(s => s.trim());
    const constraints = parts.filter(p =>
      /^(CONSTRAINT\b|CHECK\s*\(|UNIQUE\s*\(|FOREIGN\s+KEY\s*\()/i.test(p)
    );
    return constraints.length ? ', ' + constraints.join(', ') : '';
  })();

  const indexes = (q(`PRAGMA index_list(${escapeIdent(table)})`).all() as Array<{ name: string; unique: number; origin: string; partial: number }>)
    .filter(ix => ix.origin === 'c')
    .map(ix => {
      const cols = (q(`PRAGMA index_xinfo(${escapeIdent(ix.name)})`).all() as Array<{ name: string | null; cid: number; key: number }>)
        .filter(c => c.name != null)
        .sort((a, b) => a.cid - b.cid)
        .map(c => escapeIdent(String(c.name)));
      return {
        name: ix.name,
        unique: !!(ix.unique | 0),
        sql: `CREATE ${ix.unique ? 'UNIQUE ' : ''}INDEX ${escapeIdent(ix.name)} ON ${escapeIdent(table)}(${cols.join(', ')})`
      };
    });

  const triggers = q(`SELECT name, sql FROM sqlite_master WHERE type='trigger' AND tbl_name=@t AND sql IS NOT NULL`)
    .all({ t: table }) as Array<{ name: string; sql: string }>;

  const fkRows = q(`PRAGMA foreign_key_list(${escapeIdent(table)})`).all() as Array<{
    id: number; seq: number; table: string; from: string; to: string; on_update: string; on_delete: string; match: string;
  }>;
  const fkGroups = new Map<number, typeof fkRows>();
  for (const r of fkRows) {
    if (!fkGroups.has(r.id)) fkGroups.set(r.id, []);
    fkGroups.get(r.id)!.push(r);
  }
  const fkTableLevel = [...fkGroups.values()].map(g => {
    const ref = g[0];
    const fromCols = g.map(x => escapeIdent(x.from)).join(', ');
    const toCols = g.map(x => escapeIdent(x.to)).join(', ');
    const onUpd = ref.on_update && ref.on_update.toUpperCase() !== 'NONE' ? ` ON UPDATE ${ref.on_update}` : '';
    const onDel = ref.on_delete && ref.on_delete.toUpperCase() !== 'NONE' ? ` ON DELETE ${ref.on_delete}` : '';
    const match = ref.match && ref.match.toUpperCase() !== 'NONE' ? ` MATCH ${ref.match}` : '';
    return `FOREIGN KEY (${fromCols}) REFERENCES ${escapeIdent(ref.table)}(${toCols})${onUpd}${onDel}${match}`;
  });
  const fkConstraintDDL = fkTableLevel.length ? ', ' + fkTableLevel.join(', ') : '';

  const xinfo = q(`PRAGMA table_xinfo(${escapeIdent(table)})`).all() as Array<{
    cid: number; name: string; type: string | null; notnull: number; dflt_value: any; pk: number; hidden: number;
  }>;
  const baseInfo = (xinfo.length ? xinfo : curInfo).slice();

  function buildColDef(c: (typeof baseInfo)[number]) {
    const typ = (c.type ?? '').trim();
    const nn = ((c.notnull | 0) === 1) ? ' NOT NULL' : '';
    const pkd = (c.pk | 0) ? ' PRIMARY KEY' : '';
    const dft = (c.dflt_value != null) ? ` DEFAULT ${c.dflt_value}` : '';
    return `${escapeIdent(c.name)}${typ ? ' ' + typ : ''}${nn}${pkd}${dft}`;
  }

  const newColsDef = baseInfo.map(buildColDef).join(', ');
  const tableSuffix = `${fkConstraintDDL}${withoutRowid ? ' WITHOUT ROWID' : ''}`;
  const tmp = `_tmp_${table}_${Date.now().toString(36)}`;

  const names = baseInfo.map(c => c.name);
  const colList = names.map(escapeIdent).join(', ');

  const begin = () => db.exec('BEGIN IMMEDIATE; PRAGMA foreign_keys=OFF;');
  const commit = () => db.exec('PRAGMA foreign_keys=ON; COMMIT;');
  const rollback = () => { try { db.exec('ROLLBACK; PRAGMA foreign_keys=ON;'); } catch { } };

  try {
    begin();

    const patchedColsDef = newColsDef.replace(
      /\bid\b\s+INTEGER\s+PRIMARY\s+KEY\b/i,
      (m) => /\bAUTOINCREMENT\b/i.test(tblSql) ? `${m} AUTOINCREMENT` : m
    );

    db.exec(`CREATE TABLE ${escapeIdent(tmp)} (${patchedColsDef}${tableSuffix ? ', ' + tableSuffix.replace(/^,\s*/, '') : ''});`);

    if (colList) {
      db.exec(`INSERT INTO ${escapeIdent(tmp)} (${colList}) SELECT ${colList} FROM ${escapeIdent(table)};`);
    }

    db.exec(`DROP TABLE ${escapeIdent(table)};`);
    db.exec(`ALTER TABLE ${escapeIdent(tmp)} RENAME TO ${escapeIdent(table)};`);

    for (const ix of indexes) { try { db.exec(ix.sql); } catch { } }
    for (const tr of triggers) { try { db.exec(tr.sql); } catch { } }

    try {
      const fkErrs = db.prepare('PRAGMA foreign_key_check').all() as any[];
      if (fkErrs.length) throw new Error(`foreign_key_check failed: ${fkErrs.length} violation(s)`);
    } catch { /* ignore */ }

    commit();
  } catch (e) {
    rollback();
    throw e;
  }
}
