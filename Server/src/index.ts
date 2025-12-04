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
import 'dotenv/config';

// ────────────────────────────────────────────────────────────
// ENV
// ────────────────────────────────────────────────────────────
const PORT = process.env.PORT ? Number(process.env.PORT) : 4000;
const DATA_DIR = process.env.XQLITE_DATA_DIR || path.resolve(process.cwd(), 'data');
const PROJECT_FALLBACK = 'default';
const READONLY = process.env.XQLITE_READONLY === '1';

// 옵션: 패킷/에러 로깅
const LOG_PACKETS = process.env.XQLITE_LOG_PACKETS === '1';
const LOG_SQL = process.env.XQLITE_LOG_SQL === '1';

// Presence(접속 표시)는 짧게, Lock 은 재시작 후에도 보이도록 길게 유지
const PRESENCE_TTL_MS = 10_000; // 10초

// 잠금 TTL (기본: 24시간).
// 환경변수 XQLITE_LOCK_TTL_SEC(초 단위)로 조정 가능.
// 최소 60초, 최대 7일로 강제.
const LOCK_TTL_MS = (() => {
  const raw = process.env.XQLITE_LOCK_TTL_SEC;
  if (!raw) {
    return 24 * 60 * 60 * 1000; // 24시간
  }
  const sec = Number(raw);
  if (!Number.isFinite(sec) || sec <= 0) {
    return 24 * 60 * 60 * 1000;
  }
  const ms = sec * 1000;
  const min = 60_000;                           // 최소 60초
  const max = 7 * 24 * 60 * 60 * 1000;          // 최대 7일
  return Math.min(Math.max(ms, min), max);
})();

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

// NEW: PK 값 안전 보정
function coercePkValue(pkTypeRaw: string | null | undefined, raw: any): string | number {
  const t = (pkTypeRaw ?? '').toUpperCase();
  if (t === '' || t === 'INTEGER' || t === 'INT') {
    const n = Number(raw);
    return Number.isFinite(n) ? (n % 1 === 0 ? n : Math.trunc(n)) : raw;
  }
  return String(raw ?? '');
}

// ────────────────────────────────────────────────────────────
// unified error logger
// ────────────────────────────────────────────────────────────
function logError(tag: string, err: unknown) {
  try {
    const anyErr = err as any;
    const msg = anyErr?.message ?? String(anyErr);
    const stack = anyErr?.stack;
    if (stack) console.error(`[${tag}]`, msg, '\n', stack);
    else console.error(`[${tag}]`, msg);
  } catch {
    console.error(`[${tag}]`, err);
  }
}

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
    lockReleaseForCells: (count: number) => Database.Statement;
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

  if (LOG_SQL) {
    const _exec = db.exec.bind(db);
    db.exec = (sql: string) => { console.log('[SQL/exec]', sql.split('\n').map(s => s.trim()).join(' ')); return _exec(sql); };
  }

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

    // 선택 영역 해제: 특정 사용자(by)의 특정 셀 목록만 삭제
    lockReleaseForCells: (count: number) => db.prepare(`
      DELETE FROM admin._locks
      WHERE by = ? AND cell IN (${Array(count).fill('?').join(',')})
    `),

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
  publishEvents(bundle, Math.max(0, rv - BROADCAST_BACKSCAN)).catch((e) => {
    logError('broadcast/publish error', e);
  });
}

// ────────────────────────────────────────────────────────────
// 예약 컬럼(대소문자 무시)
// ────────────────────────────────────────────────────────────
const RESERVED_MAIN_LC = new Set(['id']); // 서버 관리 PK 등

// (대소문자 무시) 필요한 컬럼 자동 추가
function ensureColumns(bundle: DBBundle, table: string, columns: string[]) {
  if (!columns.length) return;

  const info = bundle.stmts.tableInfo(table);
  const existingLc = new Set(info.map(c => (c.name ?? '').trim().toLowerCase()));

  const toAdd = columns
    .map(c => (c ?? '').trim())
    .filter(c => c.length > 0)
    .filter(c => {
      const lc = c.toLowerCase();
      if (RESERVED_MAIN_LC.has(lc)) return false;
      if (existingLc.has(lc)) return false;
      return true;
    });

  if (toAdd.length === 0) return;

  const tx = bundle.db.transaction(() => {
    for (const name of toAdd) {
      bundle.db.exec(
        `ALTER TABLE ${escapeIdent(table)} ADD COLUMN ${escapeIdent(name)} TEXT`
      );
      existingLc.add(name.toLowerCase());
    }
  });
  tx();
}

// ────────── desiredSchema 적용 (Sync 용) ──────────

function applyDesiredSchema(bundle: DBBundle, rawDesired: any, errors: string[]) {
  if (!rawDesired) return;

  type TableSpec = { table: string; columns: Array<{ name?: string; type?: string | null; pk?: boolean; notNull?: boolean }> };

  const specs: TableSpec[] = [];

  function pushSpec(t: any) {
    if (!t) return;

    const table = (t.table ?? t.name ?? '').trim();
    const colsRaw = Array.isArray(t.columns) ? t.columns : [];

    // 🔧 타입 명시
    type ColDesc = { name: string; type: string | null; pk: boolean; notNull: boolean };

    const cols: ColDesc[] = colsRaw.map((c: any) => ({
      name: (c?.name ?? '').trim(),
      type: (c?.type ?? null),
      pk: !!c?.pk,
      notNull: !!c?.notNull,
    }));

    // 🔧 이제 c는 ColDesc로 인식되어 c.name 오류 없음
    if (!cols.some(c => c.name)) return;

    specs.push({ table, columns: cols });
  }

  if (Array.isArray(rawDesired?.tables)) {
    for (const t of rawDesired.tables) pushSpec(t);
  } else if (Array.isArray(rawDesired)) {
    for (const t of rawDesired) pushSpec(t);
  } else if (typeof rawDesired === 'object') {
    if (rawDesired.table || rawDesired.name) {
      pushSpec(rawDesired);
    } else {
      for (const [k, v] of Object.entries(rawDesired)) {
        if (!v) continue;
        pushSpec({ table: k, ...(v as any) });
      }
    }
  }

  for (const spec of specs) {
    applyDesiredTableSpec(bundle, spec, errors);
  }
}

function applyDesiredTableSpec(
  bundle: DBBundle,
  spec: { table: string; columns: Array<{ name?: string; type?: string | null; pk?: boolean; notNull?: boolean }> },
  errors: string[],
) {
  const table = spec.table;
  const desiredCols = spec.columns.filter(c => (c.name ?? '').trim().length > 0);
  if (!table || desiredCols.length === 0) return;

  const info0 = bundle.stmts.tableInfo(table);
  if (info0.length === 0) {
    // 테이블이 없으면 생성
    const pkCol = desiredCols.find(c => c.pk) ?? desiredCols[0];
    const pkName = (pkCol.name ?? '').trim();
    const pkType = (pkCol.type ?? '').trim().toUpperCase();

    const colDefs: string[] = [];
    for (const c of desiredCols) {
      const name = (c.name ?? '').trim();
      if (!name) continue;
      let t = (c.type ?? '').trim().toUpperCase();
      if (!t) t = name.toLowerCase() === pkName.toLowerCase() ? 'INTEGER' : 'TEXT';
      const notNull = c.notNull ? ' NOT NULL' : '';
      const pk = name.toLowerCase() === pkName.toLowerCase() ? ' PRIMARY KEY' : '';
      colDefs.push(`${escapeIdent(name)} ${t}${notNull}${pk}`);
    }

    if (colDefs.length === 0) return;
    const sql = `CREATE TABLE IF NOT EXISTS ${escapeIdent(table)} ( ${colDefs.join(', ')} )`;

    try {
      bundle.db.exec(sql);
    } catch (e: any) {
      errors.push(`schema_create_failed:${table}:${e?.message ?? e}`);
      logError('[sync/createTable]', e);
    }
    return;
  }

  // 이미 있는 테이블이면, 원하는 컬럼이 없을 때만 ADD COLUMN (DROP/타입변경은 여기서 하지 않음)
  const existingLc = new Set(info0.map(c => (c.name ?? '').trim().toLowerCase()));

  const toAdd = desiredCols
    .map(c => (c.name ?? '').trim())
    .filter(n => n.length > 0)
    .filter(n => !existingLc.has(n.toLowerCase()))
    .filter(n => !RESERVED_MAIN_LC.has(n.toLowerCase()));

  if (toAdd.length === 0) return;

  const tx = bundle.db.transaction(() => {
    for (const name of toAdd) {
      const desc = desiredCols.find(c => (c.name ?? '').trim().toLowerCase() === name.toLowerCase());
      const t = (desc?.type ?? '').trim().toUpperCase() || 'TEXT';
      const notNull = desc?.notNull ? ' NOT NULL' : '';
      bundle.db.exec(
        `ALTER TABLE ${escapeIdent(table)} ADD COLUMN ${escapeIdent(name)} ${t}${notNull}`,
      );
      existingLc.add(name.toLowerCase());
    }
  });

  try { tx(); } catch (e: any) {
    errors.push(`schema_add_columns_failed:${table}:${e?.message ?? e}`);
    logError('[sync/addColumns]', e);
  }
}

// ────────── rowChanges 적용 (Sync 용) ──────────

function applyRowChangesSync(
  bundle: DBBundle,
  rawChanges: any[],
  assigned: Array<{ table: string; temp_row_key: string | null; new_id: string }>,
  conflicts: any[],
  errors: string[],
) {
  if (!Array.isArray(rawChanges) || rawChanges.length === 0) return;

  type Change = { table?: string; row_key?: any; deleted?: any; cells?: any };

  const byTable = new Map<string, Change[]>();

  for (const r of rawChanges as Change[]) {
    const table = (r.table ?? '').trim();
    if (!table) continue;
    if (!byTable.has(table)) byTable.set(table, []);
    byTable.get(table)!.push(r);
  }

  for (const [table, changes] of byTable.entries()) {
    let info0 = bundle.stmts.tableInfo(table);
    if (info0.length === 0) {
      try {
        bundle.db.exec(`CREATE TABLE IF NOT EXISTS ${escapeIdent(table)} ( id INTEGER PRIMARY KEY )`);
        info0 = bundle.stmts.tableInfo(table);
      } catch (e: any) {
        errors.push(`sync_create_table_failed:${table}:${e?.message ?? e}`);
        logError('[sync/autoCreate]', e);
        continue;
      }
    }
    if (info0.length === 0) continue;

    const pk = info0.find(c => (c.pk | 0) > 0)?.name ?? 'id';
    const pkType = (info0.find(c => (c.pk | 0) > 0)?.type || '').toUpperCase();

    const nameMap = new Map<string, string>();
    for (const c of info0) {
      const n = (c.name ?? '').trim();
      if (!n) continue;
      nameMap.set(n.toLowerCase(), n);
    }

    for (const ch of changes) {
      const rowKeyRaw = ch.row_key;
      const isDelete = !!ch.deleted;

      const cellsInput = (ch.cells && typeof ch.cells === 'object') ? ch.cells as Record<string, any> : {};
      const kv: Record<string, any> = {};
      const mappedCols: string[] = [];

      for (const k of Object.keys(cellsInput)) {
        if (k === '__row') continue;
        const keyTrim = String(k).trim();
        if (!keyTrim) continue;
        if (keyTrim.toLowerCase() === pk.toLowerCase()) continue;
        const real = nameMap.get(keyTrim.toLowerCase()) ?? keyTrim;
        kv[real] = cellsInput[k];
        mappedCols.push(real);
      }

      const cols = Array.from(new Set(mappedCols));
      const hasAnyUserValue = cols.some(c => {
        const v = kv[c];
        return v != null && String(v).length > 0;
      });

      const tempRowKey = (typeof cellsInput['__row'] === 'string' && cellsInput['__row'].trim().length > 0)
        ? String(cellsInput['__row']).trim()
        : null;

      // 삭제 패치
      if (isDelete) {
        const rowKeyStr = String(rowKeyRaw ?? '').trim();
        if (!rowKeyStr) continue;

        const id = coercePkValue(pkType, rowKeyStr);
        const rv = nextRowVersion(bundle);
        const ts = nowMs();

        bundle.stmts.insertEvent.run({
          row_version: rv,
          ts,
          table_name: table,
          row_key: String(id),
          deleted: 1,
          cells: JSON.stringify({}),
        });
        bundle.stmts.rowStateUpsert.run({
          table_name: table,
          row_key: String(id),
          row_version: rv,
          ts,
          deleted: 1,
        });
        bundle.stmts.auditInsert.run({
          ts,
          user: 'excel',
          table_name: table,
          row_key: String(id),
          column: 'deleted',
          old_value: '0',
          new_value: '1',
          row_version: rv,
        });
        continue;
      }

      const hasPk = (() => {
        const s = String(rowKeyRaw ?? '').trim();
        return s.length > 0;
      })();

      const rv = nextRowVersion(bundle);
      const ts = nowMs();

      if (!hasPk) {
        if (!(pk === 'id' && (pkType === '' || pkType === 'INTEGER'))) {
          errors.push(`sync: table ${table} has non-integer PK; cannot auto-assign for rows without PK`);
          continue;
        }

        const infoIns = bundle.db
          .prepare(`INSERT INTO ${escapeIdent(table)} DEFAULT VALUES`)
          .run();
        const newId = Number(infoIns.lastInsertRowid);

        if (hasAnyUserValue && cols.length > 0) {
          const param: any = { id: newId };
          const setClauses: string[] = [];
          cols.forEach((c, idx) => {
            const pname = `p${idx}`;
            setClauses.push(`${escapeIdent(c)}=@${pname}`);
            param[pname] = kv[c];
          });
          const sets = setClauses.join(', ');
          bundle.db
            .prepare(`UPDATE ${escapeIdent(table)} SET ${sets} WHERE id=@id`)
            .run(param);
        }

        bundle.stmts.auditInsert.run({
          ts,
          user: 'excel',
          table_name: table,
          row_key: String(newId),
          column: hasAnyUserValue ? '(new)' : '(alloc)',
          old_value: null,
          new_value: null,
          row_version: rv,
        });
        bundle.stmts.insertEvent.run({
          row_version: rv,
          ts,
          table_name: table,
          row_key: String(newId),
          deleted: 0,
          cells: JSON.stringify(hasAnyUserValue ? kv : {}),
        });
        bundle.stmts.rowStateUpsert.run({
          table_name: table,
          row_key: String(newId),
          row_version: rv,
          ts,
          deleted: 0,
        });

        assigned.push({
          table,
          temp_row_key: tempRowKey,
          new_id: String(newId),
        });
      } else {
        const rowKeyStr = String(rowKeyRaw ?? '').trim();
        const id = coercePkValue(pkType, rowKeyStr);
        const before = bundle.stmts.selectRowByPk(table, pk, id) ?? null;

        if (before) {
          if (cols.length > 0) {
            const param: any = { pk: id };
            const setClauses: string[] = [];
            cols.forEach((c, idx) => {
              const pname = `p${idx}`;
              setClauses.push(`${escapeIdent(c)}=@${pname}`);
              param[pname] = kv[c];
            });
            const sets = setClauses.join(', ');
            bundle.db
              .prepare(`UPDATE ${escapeIdent(table)} SET ${sets} WHERE ${escapeIdent(pk)}=@pk`)
              .run(param);
          }
        } else {
          const allCols = [pk, ...cols];
          if (allCols.length > 0) {
            const param: any = {};
            const colIdLc = pk.toLowerCase();
            const placeholders: string[] = [];
            allCols.forEach((c, idx) => {
              const pname = `p${idx}`;
              placeholders.push(`@${pname}`);
              if (c.toLowerCase() === colIdLc) param[pname] = id;
              else param[pname] = kv[c];
            });
            bundle.db
              .prepare(`INSERT INTO ${escapeIdent(table)}(${allCols.map(escapeIdent).join(', ')}) VALUES(${placeholders.join(', ')})`)
              .run(param);
          }
        }

        for (const c of cols) {
          const oldVal = before ? (before[c] != null ? String(before[c]) : null) : null;
          const newVal = kv[c] != null ? String(kv[c]) : null;
          bundle.stmts.auditInsert.run({
            ts,
            user: 'excel',
            table_name: table,
            row_key: String(id),
            column: c,
            old_value: oldVal,
            new_value: newVal,
            row_version: rv,
          });
        }

        bundle.stmts.insertEvent.run({
          row_version: rv,
          ts,
          table_name: table,
          row_key: String(id),
          deleted: 0,
          cells: JSON.stringify(kv),
        });
        bundle.stmts.rowStateUpsert.run({
          table_name: table,
          row_key: String(id),
          row_version: rv,
          ts,
          deleted: 0,
        });
      }
    }
  }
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
    schema_hash: String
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

  # 🔒 현재 살아있는 잠금 정보 (Q_LOCKS 에 맞춤)
  type Lock {
    resource_key: String!
    owner: String!
    updated_at: Float!
  }

  # ── normalized snapshot (id + row_version + deleted + cells)
  type RowSnapshot {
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
    rowsSnapshot(table: String!, include_deleted: Boolean, project: String): [RowSnapshot!]!
    rowState(table: String!, keys: [String!], project: String): [RowState!]!
    meta(project: String): JSON
    audit_log(since_version: Int, project: String): [Audit!]!
    presence(project: String): [PresenceItem!]!
    tableColumns(table: String!, project: String): [ColumnInfo!]!
    exportDatabase(project: String): String
    health: String!

    # 🔒 현재 활성 잠금 목록
    locks(project: String): [Lock!]!
  }

  enum SyncMode {
    FULL      # Commit / 헤더 변경 + 데이터
    DATA_ONLY # 셀 자동 저장 / 펜딩 플러시
  }

  type Mutation {
    upsertCells(cells: [CellEditInput!]!, project: String): UpsertResult!
    upsertRows(table: String!, rows: [JSON!]!, project: String): UpsertResult!

    # 스키마 + 데이터 통합 Sync
    sync(
      baseSchemaHash: String!
      desiredSchema: JSON!
      rowChanges: [JSON!]!
      project: String
      mode: SyncMode!
    ): UpsertResult!

    deleteRows(table: String!, keys: [String!]!, hard: Boolean, project: String): Ok!
    createTable(table: String!, key: String!, project: String): Ok!
    addColumns(table: String!, columns: [ColumnDefInput!]!, project: String): Ok!
    dropColumns(table: String!, names: [String!]!, project: String): Ok!
    renameColumns(table: String!, renames: [RenameDefInput!]!, project: String): Ok!
    alterColumns(table: String!, alters: [AlterDefInput!]!, project: String): Ok!
    presenceTouch(nickname: String!, sheet: String, cell: String, project: String): Ok!
    acquireLock(cell: String!, by: String!, project: String): Ok!
    releaseLocksBy(by: String!, project: String): Ok!
    releaseLocks(cells: [String!]!, by: String!, project: String): Ok!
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
  try {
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
    if (LOG_PACKETS) {
      console.log(`[PUB] rows-events -> max=${maxRow} patches=${patches.length} since=${since} project=${bundle.project}`);
    }
    await pubsub.publish('rows-events', { max_row_version: maxRow, max_by_table: maxByTable, patches });
  } catch (e: any) {
    logError('publishEvents error', e);
    throw e;
  }
}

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
      if (LOG_PACKETS) console.log(`[QUERY rows] project=${bundle.project} since=${since} table=${args.table ?? '*'} -> patches=${patches.length} max=${max}`);
      return { max_row_version: max, max_by_table: maxByTable, patches };
    },

    rowsSnapshot: (_: unknown, args: { table: string; include_deleted?: boolean; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (info.length === 0) return [];
      const pk = info.find(c => (c.pk | 0) > 0)?.name ?? 'id';
      const cols = info.map(c => c.name);
      const colList = cols.map(escapeIdent).join(', ');
      const whereDel = args.include_deleted ? '' : `AND COALESCE(rs.deleted,0)=0`;
      const sql = `
        SELECT ${colList},
               COALESCE(rs.row_version, 0) AS row_version,
               COALESCE(rs.deleted, 0)      AS deleted
        FROM ${escapeIdent(args.table)} m
        LEFT JOIN admin._row_state rs
          ON rs.table_name=@t AND rs.row_key = m.${escapeIdent(pk)}
        WHERE 1=1
        ${whereDel}
        ORDER BY m.${escapeIdent(pk)}
      `;
      const rows = bundle.db.prepare(sql).all({ t: args.table }) as Array<Record<string, any>>;
      const out = rows.map(r => {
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
      if (LOG_PACKETS) console.log(`[QUERY rowsSnapshot] project=${bundle.project} table=${args.table} -> count=${out.length}`);
      return out;
    },

    rowState: (_: unknown, args: { table: string; keys?: string[]; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      if (!args.keys || args.keys.length === 0) {
        const all = bundle.stmts.rowStateGetAll.all({ table: args.table }) as Array<{ row_key: string; row_version: number; ts: number; deleted: number }>;
        if (LOG_PACKETS) console.log(`[QUERY rowState] project=${bundle.project} table=${args.table} keys=ALL -> ${all.length}`);
        return all.map(r => ({ row_key: r.row_key, row_version: r.row_version | 0, updated_at: r.ts, deleted: r.deleted | 0 }));
      } else {
        const stmt = bundle.stmts.rowStateGetKeys(args.keys.length);
        const list = stmt.all(args.table, ...args.keys) as Array<{ row_key: string; row_version: number; ts: number; deleted: number }>;
        if (LOG_PACKETS) console.log(`[QUERY rowState] project=${bundle.project} table=${args.table} keys=${args.keys.length} -> ${list.length}`);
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
      if (LOG_PACKETS) console.log(`[QUERY meta] project=${bundle.project} tables=${schema.length} max=${max}`);
      return { meta: { max_row_version: String(max), schema_hash }, schema };
    },

    audit_log: (_: unknown, args: { since_version?: number; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const since = capInt32(Number(args.since_version ?? 0));
      const rows = bundle.stmts.auditSince.all({ since }) as Array<{
        ts: number; user: string; table_name: string; row_key: string; column: string | null;
        old_value: string | null; new_value: string | null; row_version: number;
      }>;
      if (LOG_PACKETS) console.log(`[QUERY audit_log] project=${bundle.project} since=${since} -> ${rows.length}`);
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
      if (LOG_PACKETS) console.log(`[QUERY presence] project=${bundle.project} -> ${rows.length}`);
      return rows.map(r => ({ nickname: r.nickname, sheet: r.sheet, cell: r.cell, updated_at: r.updated_at }));
    },

    tableColumns: (_: unknown, args: { table: string; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (LOG_PACKETS) console.log(`[QUERY tableColumns] project=${bundle.project} table=${args.table} -> ${info.length}`);
      return info.map(c => ({ name: c.name, type: c.type ?? '', notnull: !!(c.notnull | 0), pk: !!(c.pk | 0) }));
    },

    exportDatabase: (_: unknown, args: { project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const buf = fs.readFileSync(dataPath(bundle.project));
      if (LOG_PACKETS) console.log(`[QUERY exportDatabase] project=${bundle.project} size=${buf.byteLength}B`);
      return buf.toString('base64');
    },

    health: () => 'ok',

    locks: (_: unknown, args: { project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      const cutoff = nowMs() - LOCK_TTL_MS;
      const rows = bundle.db
        .prepare(`
          SELECT cell, by, updated_at
          FROM admin._locks
          WHERE updated_at >= @cutoff
          ORDER BY updated_at DESC
        `)
        .all({ cutoff }) as Array<{ cell: string; by: string; updated_at: number }>;

      if (LOG_PACKETS) {
        console.log(`[QUERY locks] project=${bundle.project} ttlMs=${LOCK_TTL_MS} -> ${rows.length}`);
      }

      // Q_LOCKS: query { locks { resource_key owner } } 에 맞춰 필드 이름 매핑
      return rows.map(r => ({
        resource_key: r.cell,
        owner: r.by,
        updated_at: r.updated_at,
      }));
    },
  },

  Mutation: {
    presenceTouch: (_: unknown, args: { nickname: string; sheet?: string; cell?: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      bundle.stmts.presenceUpsert.run({
        nickname: args.nickname, sheet: args.sheet ?? null, cell: args.cell ?? null, updated_at: nowMs(),
      });
      if (LOG_PACKETS) console.log(`[MUT presenceTouch] ${args.nickname} @ ${args.sheet ?? ''} ${args.cell ?? ''} project=${bundle.project}`);
      return { ok: true };
    },

    acquireLock: (_: unknown, args: { cell: string; by: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      bundle.stmts.lockAcquire.run({ cell: args.cell, by: args.by, updated_at: nowMs() });
      if (LOG_PACKETS) console.log(`[MUT acquireLock] ${args.cell} by=${args.by} project=${bundle.project}`);
      return { ok: true };
    },

    releaseLocksBy: (_: unknown, args: { by: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      bundle.stmts.lockReleaseBy.run({ by: args.by });
      if (LOG_PACKETS) console.log(`[MUT releaseLocksBy] by=${args.by} project=${bundle.project}`);
      return { ok: true };
    },

    releaseLocks: (_: unknown, args: { cells: string[]; by: string; project?: string }, ctx: any) => {
      const cells = (args.cells ?? [])
        .map(c => c.trim())
        .filter(c => c.length > 0);

      if (cells.length === 0) {
        return { ok: true };
      }

      if (READONLY) return { ok: true };

      const bundle = bundleFrom(ctx, args.project);
      const stmt = bundle.stmts.lockReleaseForCells(cells.length);
      // 첫 번째 ? = by, 나머지 ? = cell 목록
      stmt.run(args.by, ...cells);

      if (LOG_PACKETS) {
        console.log(`[MUT releaseLocks] by=${args.by} cells=${cells.length} project=${bundle.project}`);
      }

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
      if (LOG_PACKETS) console.log(`[DDL createTable] ${args.table} key=${args.key} project=${bundle.project}`);
      return { ok: true };
    },

    // (대소문자 무시) addColumns
    addColumns: (_: unknown, args: { table: string; columns: Array<{ name: string; type?: string; notNull?: boolean; check?: string }>; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      const cols = args.columns.map(c => ({
        name: (c.name ?? '').trim(),
        type: sqlType(c.type),
        check: (c.check ?? '').trim(),
        notNull: !!c.notNull,
      }));
      const exists = bundle.stmts.tableInfo(args.table).map(x => x.name ?? '');
      const existLc = new Set(exists.map(s => s.trim().toLowerCase()));

      const tx = bundle.db.transaction(() => {
        for (const c of cols) {
          const nameLc = c.name.toLowerCase();
          if (!c.name) continue;
          if (RESERVED_MAIN_LC.has(nameLc)) continue;
          if (existLc.has(nameLc)) continue;

          let ddl = `ALTER TABLE ${escapeIdent(args.table)} ADD COLUMN ${escapeIdent(c.name)} ${c.type}`;
          if (c.check) ddl += ` CHECK(${c.check})`;
          if (c.notNull) ddl += ` NOT NULL DEFAULT ${defaultLiteralFor(c.type)}`;
          bundle.db.exec(ddl);
          existLc.add(nameLc);
        }
      });
      tx();
      bumpAndBroadcast(bundle);
      if (LOG_PACKETS) console.log(`[DDL addColumns] ${args.table} +${cols.length} project=${bundle.project}`);
      return { ok: true };
    },

    dropColumns: (_: unknown, args: { table: string; names: string[]; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (!info.length) return { ok: true };
      const pk = info.find(c => (c.pk | 0) > 0)?.name ?? 'id';
      const targets = (args.names ?? [])
        .map(n => (n ?? '').trim())
        .filter(n => n && n.toLowerCase() !== pk.toLowerCase() && !RESERVED_MAIN_LC.has(n.toLowerCase()));
      if (!targets.length) return { ok: true };

      let allOk = true;
      for (const n of targets) {
        try { bundle.db.exec(`ALTER TABLE ${escapeIdent(args.table)} DROP COLUMN ${escapeIdent(n)}`); }
        catch { allOk = false; break; }
      }
      if (allOk) { bumpAndBroadcast(bundle); if (LOG_PACKETS) console.log(`[DDL dropColumns] ${args.table} -${targets.length} project=${bundle.project}`); return { ok: true }; }

      const cols = bundle.stmts.tableInfo(args.table);
      const kept = cols.filter(c => !targets.some(t => t.toLowerCase() === (c.name ?? '').toLowerCase()));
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
      if (LOG_PACKETS) console.log(`[DDL dropColumns/rebuild] ${args.table} -${targets.length} project=${bundle.project}`);
      return { ok: true };
    },

    // (대소문자 무시) renameColumns 안전장치 추가
    renameColumns: (_: unknown, args: { table: string; renames: Array<{ from: string; to: string }>; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      const info = bundle.stmts.tableInfo(args.table);
      if (info.length === 0) return { ok: true };

      const reserved = new Set(['row_version', 'updated_at', 'deleted']);
      const pk = info.find(c => (c.pk | 0) > 0)?.name;
      const exists = new Set(info.map(c => c.name));
      const existLc = new Set(info.map(c => (c.name ?? '').toLowerCase()));

      const tx = bundle.db.transaction(() => {
        for (const r of args.renames) {
          const from = (r?.from ?? '').trim();
          const to = (r?.to ?? '').trim();
          if (!from || !to) continue;
          const fromLc = from.toLowerCase();
          const toLc = to.toLowerCase();

          // 대소문자만 다른 리네임 방지
          if (fromLc === toLc) continue;

          if (pk && fromLc === pk.toLowerCase()) continue;
          if (reserved.has(from)) continue;

          // 대상 이름 충돌(대소문자 무시) 차단
          if (existLc.has(toLc)) continue;
          if (RESERVED_MAIN_LC.has(toLc)) continue;

          const sql = `ALTER TABLE ${escapeIdent(args.table)} RENAME COLUMN ${escapeIdent(from)} TO ${escapeIdent(to)}`;
          bundle.db.exec(sql);
          exists.delete(from);
          existLc.delete(fromLc);
          exists.add(to);
          existLc.add(toLc);
        }
      });
      tx();
      bumpAndBroadcast(bundle);
      if (LOG_PACKETS) console.log(`[DDL renameColumns] ${args.table} renames=${args.renames.length} project=${bundle.project}`);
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
      if (LOG_PACKETS) console.log(`[DDL alterColumns/rebuild] ${args.table} alters=${wants.size} project=${bundle.project}`);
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
      publishEvents(bundle, Math.max(0, maxRow - BROADCAST_BACKSCAN)).catch((e) => {
        logError('[deleteRows publish error]', e);
      });
      if (LOG_PACKETS) console.log(`[MUT deleteRows] project=${bundle.project} table=${args.table} n=${args.keys.length}`);
      return { ok: true };
    },

    // drop/rename table
    dropTable: (_: unknown, args: { name: string; project?: string }, ctx: any) => {
      if (READONLY) return { ok: true };
      const bundle = bundleFrom(ctx, args.project);
      if (!tableExists(bundle, args.name)) return { ok: true };
      try {
        bundle.db.exec('BEGIN IMMEDIATE;');
        bundle.db.exec(`DROP TABLE ${escapeIdent(args.name)}`);
        bundle.db.prepare(`DELETE FROM admin._row_state   WHERE table_name=@t`).run({ t: args.name });
        bundle.db.prepare(`DELETE FROM admin._events     WHERE table_name=@t`).run({ t: args.name });
        bundle.db.prepare(`DELETE FROM admin._audit_log  WHERE table_name=@t`).run({ t: args.name });
        bundle.db.exec('COMMIT;');
        bumpAndBroadcast(bundle);
        if (LOG_PACKETS) console.log(`[DDL dropTable] ${args.name} project=${bundle.project}`);
        return { ok: true };
      } catch (e: any) {
        try { bundle.db.exec('ROLLBACK;'); } catch { }
        logError('dropTable failed', e);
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
        bundle.db.exec('COMMIT;');

        bumpAndBroadcast(bundle);
        if (LOG_PACKETS) console.log(`[DDL renameTable] ${src} -> ${dst} project=${bundle.project}`);
        return { ok: true };
      } catch (e: any) {
        try { bundle.db.exec('ROLLBACK;'); } catch { }
        logError('renameTable failed', e);
        return { ok: false, error: String(e?.message ?? e) };
      }
    },

    // upsertCells — 테이블 없으면 즉시 생성 + 계속 진행
    upsertCells: (_: unknown, args: { cells: Array<{ table: string; row_key: string; column: string; value?: string | null }>; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      if (READONLY) {
        const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
        return { max_row_version: (mv?.v ?? 0) | 0, max_by_table: computeMaxByTable(bundle), errors: ['READONLY'], conflicts: [], assigned: [] };
      }

      if (LOG_PACKETS) console.log(`[MUT upsertCells] project=${bundle.project} edits=${args.cells?.length ?? 0}`);

      const errors: string[] = [];
      const tables = new Set(args.cells.map(e => e.table));
      const existing = new Set<string>();
      // 🔧 자동 테이블 생성
      for (const t of tables) {
        const info = bundle.stmts.tableInfo(t);
        if (info.length === 0) {
          try {
            bundle.db.exec(`CREATE TABLE IF NOT EXISTS ${escapeIdent(t)} ( id INTEGER PRIMARY KEY )`);
            if (LOG_PACKETS) console.log(`[DDL createTable/auto] ${t} key=id project=${bundle.project}`);
          } catch (e) {
            errors.push(`create_table_failed:${t}`);
            logError('upsertCells/autoCreate', e);
            continue;
          }
        }
        existing.add(t);
      }

      // 필요한 컬럼 자동 추가(대소문자 무시 ensureColumns 사용)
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
          if (info.length === 0) { errors.push(`table ${g.table} not found`); continue; } // autoCreate 실패 케이스
          const pk = info.find(c => (c.pk | 0) > 0)?.name ?? 'id';
          const pkType = (info.find(c => (c.pk | 0) > 0)?.type || '').toUpperCase();

          const nameMap = new Map<string, string>();
          for (const c of info) nameMap.set(c.name.trim().toLowerCase(), c.name);

          const rawCols = Array.from(new Set(g.edits.map(e => e.column)));
          const cols = rawCols
            .map(c => nameMap.get(String(c).trim().toLowerCase()))
            .filter(real => real && real !== pk) as string[];

          const kv: Record<string, any> = {};
          for (const e of g.edits) {
            const real = nameMap.get(String(e.column).trim().toLowerCase());
            if (real && real !== pk) kv[real] = e.value ?? null;
          }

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
              const param: any = { id: newId };
              const setClauses: string[] = [];
              cols.forEach((c, idx) => {
                const pname = `p${idx}`;
                setClauses.push(`${escapeIdent(c)}=@${pname}`);
                param[pname] = kv[c];
              });
              const sets = setClauses.join(', ');
              bundle.db
                .prepare(`UPDATE ${escapeIdent(g.table)} SET ${sets} WHERE id=@id`)
                .run(param);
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
            const rowKeyCoerced = coercePkValue(pkType, g.row_key);
            const before = bundle.stmts.selectRowByPk(g.table, pk, rowKeyCoerced) ?? null;

            if (before) {
              if (cols.length > 0) {
                const param: any = { pk: rowKeyCoerced };
                const setClauses: string[] = [];
                cols.forEach((c, idx) => {
                  const pname = `p${idx}`;
                  setClauses.push(`${escapeIdent(c)}=@${pname}`);
                  param[pname] = kv[c];
                });
                const sets = setClauses.join(', ');
                bundle.db
                  .prepare(`UPDATE ${escapeIdent(g.table)} SET ${sets} WHERE ${escapeIdent(pk)}=@pk`)
                  .run(param);
              }
            } else {
              const allCols = [pk, ...cols];
              const placeholders: string[] = [];
              const param: any = { [pk]: rowKeyCoerced };
              allCols.forEach((c, idx) => {
                const pname = `p${idx}`;
                placeholders.push(`@${pname}`);
                param[pname] = (c === pk) ? rowKeyCoerced : kv[c];
              });
              bundle.db
                .prepare(`INSERT INTO ${escapeIdent(g.table)}(${allCols.map(escapeIdent).join(', ')}) VALUES(${placeholders.join(', ')})`)
                .run(param);
            }

            for (const c of cols) {
              const oldVal = before ? (before[c] != null ? String(before[c]) : null) : null;
              const newVal = kv[c] != null ? String(kv[c]) : null;
              bundle.stmts.auditInsert.run({
                ts, user: 'excel', table_name: g.table, row_key: String(rowKeyCoerced),
                column: c, old_value: oldVal, new_value: newVal, row_version: rv,
              });
            }

            bundle.stmts.insertEvent.run({
              row_version: rv, ts, table_name: g.table, row_key: String(rowKeyCoerced), deleted: 0, cells: JSON.stringify(kv),
            });
            bundle.stmts.rowStateUpsert.run({
              table_name: g.table, row_key: String(rowKeyCoerced), row_version: rv, ts, deleted: 0,
            });
          }
        }
      });

      try { tx(); } catch (e: any) { errors.push(String(e?.message ?? e)); logError('upsertCells/tx error', e); }

      const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
      const maxRow = (mv?.v ?? 0) | 0;
      const maxByTable = computeMaxByTable(bundle);

      // (선택) 디버깅 보조 로그: 테이블/키/셋 수 요약
      if (LOG_PACKETS) {
        const byTable = new Map<string, number>();
        for (const e of args.cells) byTable.set(e.table, (byTable.get(e.table) ?? 0) + 1);
        console.log(`[MUT upsertCells] project=${bundle.project} tables=${[...byTable.entries()].map(([t, n]) => t + ':' + n).join(', ')} max=${maxRow}`);
      }

      publishEvents(bundle, Math.max(0, maxRow - BROADCAST_BACKSCAN)).catch((e) => {
        logError('upsertCells publish error', e);
      });
      return { max_row_version: maxRow, max_by_table: maxByTable, errors: errors.length ? errors : null, conflicts: [], assigned };
    },

    // upsertRows — 테이블 없으면 자동 생성 + 컬럼 자동 추가 포함
    upsertRows: (_: unknown, args: { table: string; rows: Array<Record<string, any>>; project?: string }, ctx: any) => {
      const bundle = bundleFrom(ctx, args.project);
      if (READONLY) {
        const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
        return { max_row_version: (mv?.v ?? 0) | 0, max_by_table: computeMaxByTable(bundle), errors: ['READONLY'], conflicts: [], assigned: [] };
      }

      // 🔧 자동 테이블 생성
      let info0 = bundle.stmts.tableInfo(args.table);
      if (info0.length === 0) {
        try {
          bundle.db.exec(`CREATE TABLE IF NOT EXISTS ${escapeIdent(args.table)} ( id INTEGER PRIMARY KEY )`);
          if (LOG_PACKETS) console.log(`[DDL createTable/auto] ${args.table} key=id project=${bundle.project}`);
          info0 = bundle.stmts.tableInfo(args.table);
        } catch (e) {
          const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
          logError('upsertRows/autoCreate', e);
          return { max_row_version: (mv?.v ?? 0) | 0, max_by_table: computeMaxByTable(bundle), errors: [`create_table_failed:${args.table}`], conflicts: [], assigned: [] };
        }
      }

      const pk0 = info0.find(c => (c.pk | 0) > 0)?.name ?? 'id';
      if (LOG_PACKETS) console.log(`[MUT upsertRows] project=${bundle.project} table=${args.table} rows=${args.rows?.length ?? 0}`);

      const errors: string[] = [];
      const assigned: Array<{ table: string; temp_row_key: string | null; new_id: string }> = [];

      // 1) 들어온 사용자 컬럼 자동 추가 (대소문자 무시)
      try {
        const proposedSet = new Set<string>();
        for (const row of (args.rows ?? [])) {
          for (const k of Object.keys(row)) {
            if (k === '__row') continue;
            if (k.toLowerCase() === pk0.toLowerCase()) continue;
            const clean = String(k).trim();
            if (clean) proposedSet.add(clean);
          }
        }
        if (proposedSet.size > 0) ensureColumns(bundle, args.table, Array.from(proposedSet));
      } catch (e: any) {
        errors.push(`ensure_columns_failed:${e?.message ?? e}`);
        if (LOG_PACKETS) console.error('[upsertRows ensureColumns] error:', e?.message ?? e);
      }

      // 2) 최신 스키마 기준 실행
      const tx2 = bundle.db.transaction(() => {
        const info2 = bundle.stmts.tableInfo(args.table);
        const pk = info2.find(c => (c.pk | 0) > 0)?.name ?? 'id';
        const pkType = (info2.find(c => (c.pk | 0) > 0)?.type || '').toUpperCase();

        const nameMap = new Map<string, string>();
        for (const c of info2) nameMap.set(c.name.trim().toLowerCase(), c.name);

        for (const row of args.rows ?? []) {
          const clientRow: number | null = Number.isFinite(+row['__row']) ? (+row['__row'] | 0) : null;
          const hasPk = Object.prototype.hasOwnProperty.call(row, pk) && String(row[pk] ?? '').trim() !== '';

          const rawKeys = Object.keys(row).filter(c => c !== '__row');
          const mappedPairs: Array<{ real: string; orig: string }> = [];
          for (const k of rawKeys) {
            const keyTrim = String(k).trim();
            if (!keyTrim || keyTrim.toLowerCase() === pk.toLowerCase()) continue;
            const real = nameMap.get(keyTrim.toLowerCase()) ?? keyTrim;
            mappedPairs.push({ real, orig: k });
          }

          const cols = Array.from(new Set(mappedPairs.map(p => p.real)));
          const kv: Record<string, any> = {};
          for (const p of mappedPairs) kv[p.real] = row[p.orig];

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
              const param: any = { id: newId };
              const setClauses: string[] = [];
              cols.forEach((c, idx) => {
                const pname = `p${idx}`;
                setClauses.push(`${escapeIdent(c)}=@${pname}`);
                param[pname] = kv[c];
              });
              const sets = setClauses.join(', ');
              bundle.db
                .prepare(`UPDATE ${escapeIdent(args.table)} SET ${sets} WHERE id=@id`)
                .run(param);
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
            const row_key = coercePkValue(pkType, row[pk]);
            const before = bundle.stmts.selectRowByPk(args.table, pk, row_key) ?? null;

            if (before) {
              if (cols.length > 0) {
                const param: any = { pk: row_key };
                const setClauses: string[] = [];
                cols.forEach((c, idx) => {
                  const pname = `p${idx}`;
                  setClauses.push(`${escapeIdent(c)}=@${pname}`);
                  param[pname] = kv[c];
                });
                const sets = setClauses.join(', ');
                bundle.db
                  .prepare(`UPDATE ${escapeIdent(args.table)} SET ${sets} WHERE ${escapeIdent(pk)}=@pk`)
                  .run(param);
              }
            } else {
              const allCols = [pk, ...cols];
              const placeholders: string[] = [];
              const param: any = { [pk]: row_key };
              allCols.forEach((c, idx) => {
                const pname = `p${idx}`;
                placeholders.push(`@${pname}`);
                param[pname] = (c === pk) ? row_key : kv[c];
              });
              bundle.db
                .prepare(`INSERT INTO ${escapeIdent(args.table)}(${allCols.map(escapeIdent).join(', ')}) VALUES(${placeholders.join(', ')})`)
                .run(param);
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

      try { tx2(); } catch (e: any) { errors.push(String(e?.message ?? e)); console.error('[upsertRows/tx error]', e?.message ?? e); }

      const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
      const maxRow = (mv?.v ?? 0) | 0;
      const maxByTable = computeMaxByTable(bundle);
      publishEvents(bundle, Math.max(0, maxRow - BROADCAST_BACKSCAN)).catch((e) => {
        console.error('[upsertRows publish error]', e?.message ?? e);
      });
      return { max_row_version: maxRow, max_by_table: maxByTable, errors: errors.length ? errors : null, conflicts: [], assigned };
    },

    // ────────────────────────────────────────────
    // 스키마 + 데이터 통합 Sync (단일 진입점)
    //   - mode = FULL      : Commit 버튼 (스키마 + 데이터 + schema_hash 게이팅)
    //   - mode = DATA_ONLY : 자동 셀 플러시 (데이터만, 스키마/해시 가벼운 모드)
    // ────────────────────────────────────────────
    sync: (
      _: unknown,
      args: {
        baseSchemaHash?: string | null;
        desiredSchema?: any;
        rowChanges: any[];
        project?: string;
        mode?: 'FULL' | 'DATA_ONLY';
      },
      ctx: any,
    ) => {
      const bundle = bundleFrom(ctx, args.project);
      const currentHash = computeSchemaHash(bundle);
      const mode = (args.mode ?? 'FULL') as 'FULL' | 'DATA_ONLY';
      const base = (args.baseSchemaHash ?? '').trim();

      // READONLY 모드는 모든 쓰기 차단 (FULL / DATA_ONLY 공통)
      if (READONLY) {
        const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
        const max = (mv?.v ?? 0) | 0;
        const maxByTable = computeMaxByTable(bundle);
        return {
          max_row_version: max,
          max_by_table: maxByTable,
          errors: ['READONLY'],
          conflicts: [],
          assigned: [],
          schema_hash: currentHash,
        };
      }

      // 🔹 FULL 모드에서만 schema_hash 게이팅
      //   - Commit 시에는 "내가 보고 있던 스키마 버전"이 맞는지 검증
      //   - DATA_ONLY 모드는 baseSchemaHash 무시 (가볍게 데이터만 반영)
      if (mode === 'FULL' && base && base !== currentHash) {
        const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
        const max = (mv?.v ?? 0) | 0;
        const maxByTable = computeMaxByTable(bundle);
        return {
          max_row_version: max,
          max_by_table: maxByTable,
          errors: ['SCHEMA_HASH_MISMATCH'],
          conflicts: [],
          assigned: [],
          schema_hash: currentHash,
        };
      }

      const errors: string[] = [];
      const conflicts: any[] = [];
      const assigned: Array<{ table: string; temp_row_key: string | null; new_id: string }> = [];

      const tx = bundle.db.transaction(() => {
        // 🔹 FULL 모드에서만 desiredSchema 적용
        if (mode === 'FULL' && args.desiredSchema) {
          try {
            applyDesiredSchema(bundle, args.desiredSchema, errors);
          } catch (e: any) {
            errors.push(`schema_apply_failed:${e?.message ?? e}`);
            logError('[sync/applyDesiredSchema]', e);
          }
        }

        const changes = Array.isArray(args.rowChanges) ? args.rowChanges : [];
        if (changes.length > 0) {
          applyRowChangesSync(bundle, changes, assigned, conflicts, errors);
        }
      });

      try {
        tx();
      } catch (e: any) {
        errors.push(String(e?.message ?? e));
        logError('[sync/tx error]', e);
      }

      const mv = bundle.stmts.selectMaxVersion.get() as { v: number };
      const max = (mv?.v ?? 0) | 0;
      const maxByTable = computeMaxByTable(bundle);
      const finalSchemaHash = computeSchemaHash(bundle);

      // 브로드캐스트는 FULL / DATA_ONLY 공통
      publishEvents(bundle, Math.max(0, max - BROADCAST_BACKSCAN)).catch((e) => {
        logError('[sync publish error]', e);
      });

      return {
        max_row_version: max,
        max_by_table: maxByTable,
        errors: errors.length ? errors : null,
        conflicts: conflicts.length ? conflicts : null,
        assigned,
        schema_hash: finalSchemaHash,
      };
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
      if (LOG_PACKETS) console.log(`[MUT rebuildRowState] project=${bundle.project} table=${args.table ?? '*'}`);
      return { ok: true };
    },
  },

  Subscription: {
    events: {
      subscribe: async function* (_: unknown, args: { since_version?: number; project?: string }, ctx: any) {
        const bundle = bundleFrom(ctx, args.project);
        const since = capInt32(Number(args.since_version ?? 0));
        if (LOG_PACKETS) console.log(`[SUB events/open] project=${bundle.project} since=${since}`);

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
function defaultLiteralFor(type: string): string {
  const t = type.toUpperCase();
  if (t === 'INTEGER' || t === 'REAL' || t === 'NUMERIC') return '0';
  return "''";
}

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
// Yoga + logging plugin
// ────────────────────────────────────────────────────────────
const schema = createSchema({ typeDefs, resolvers });

// (요약) 패킷 로그는 선택, 에러는 항상 logError로 출력
const logPlugin: any = LOG_PACKETS ? {
  onExecute({ args }: any) {
    const op = args?.document?.definitions?.find((d: any) => d.kind === 'OperationDefinition');
    const opType = op?.operation ?? 'unknown';
    const opName = op?.name?.value ?? args?.operationName ?? 'anonymous';
    const proj = projectFromCtx(args?.contextValue) ?? PROJECT_FALLBACK;
    console.log(`[GQL ${opType}] ${opName} project=${proj}`);
    return {
      onExecuteDone({ result }: any) {
        if (Array.isArray((result as any).errors) && (result as any).errors.length) {
          for (const e of (result as any).errors) logError('GQL execute', e);
        }
      }
    };
  },
  onSubscribe({ args }: any) {
    const proj = projectFromCtx(args?.contextValue) ?? PROJECT_FALLBACK;
    console.log(`[GQL subscribe] project=${proj}`);
  }
} : {};

// 상세 에러 로깅 플러그인 (파싱/검증/실행/구독 단계)
const gqlErrorPlugin: any = {
  onParse() {
    return ({ result }: any) => {
      if (result instanceof Error) logError('GQL parse', result);
    };
  },
  onValidate() {
    return ({ result }: any) => {
      if (Array.isArray(result) && result.length) {
        for (const e of result) logError('GQL validate', e);
      }
    };
  },
  onExecute() {
    return {
      onExecuteDone({ result }: any) {
        const errs = (result as any)?.errors;
        if (Array.isArray(errs) && errs.length) {
          for (const e of errs) logError('GQL execute', e);
        }
      }
    };
  },
  onSubscribe() {
    return {
      onSubscribeError({ error }: any) {
        logError('GQL subscribe', error);
      }
    };
  }
};

const yoga = createYoga({
  schema,
  // Yoga 내부 기본 로그는 비활성화하고, 에러는 우리가 직접 찍는다.
  logging: false,
  maskedErrors: false,
  plugins: LOG_PACKETS ? [logPlugin, gqlErrorPlugin] : [gqlErrorPlugin],
});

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
      } catch (e: any) { if (LOG_PACKETS) logError('cleaners error', e); }
    }
  }, CLEAN_INTERVAL_MS);
  cleaners.add(t);
}
function stopCleaners() { for (const t of cleaners) clearInterval(t); cleaners.clear(); }

httpServer.listen(PORT, () => {
  startCleaners();
  console.log(`${new Date().toISOString()} XQLite server ready on :${PORT} (data dir: ${DATA_DIR}) RO=${READONLY ? '1' : '0'} LOG=${LOG_PACKETS ? '1' : '0'} PRESENCE_TTL_MS=${PRESENCE_TTL_MS} LOCK_TTL_MS=${LOCK_TTL_MS}`);
});

// HTTP 레벨 에러 로깅
httpServer.on('error', (e) => logError('httpServer', e));
httpServer.on('clientError', (e) => logError('httpClient', e));

// graceful shutdown
function shutdown(code = 0) {
  try { stopCleaners(); } catch { }
  try { httpServer.close(() => { }); } catch { }
  try { closeAll(); } catch { }
  setTimeout(() => process.exit(code), 200).unref();
}
process.on('SIGINT', () => { console.log('SIGINT'); shutdown(0); });
process.on('SIGTERM', () => { console.log('SIGTERM'); shutdown(0); });
process.on('uncaughtException', (err) => { logError('uncaughtException', err); });
process.on('unhandledRejection', (reason) => { logError('unhandledRejection', reason); });

// ────────────────────────────────────────────────────────────
// rebuildTableWithAlters
// ────────────────────────────────────────────────────────────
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
  const wantsMap = wants ?? new Map();
  const perColCheck = new Map<string, string | null>();

  for (const c of baseInfo) {
    const w = wantsMap.get(c.name);
    if (!w) continue;
    if (w.toType != null) c.type = sqlType(String(w.toType));
    if (w.toNotNull != null) c.notnull = w.toNotNull ? 1 : 0;
    if (w.toCheck != null) perColCheck.set(c.name, String(w.toCheck).trim() || null);
  }

  function buildColDef(c: (typeof baseInfo)[number]) {
    const typ = (c.type ?? '').trim();
    const nn = ((c.notnull | 0) === 1) ? ' NOT NULL' : '';
    const pkd = (c.pk | 0) ? ' PRIMARY KEY' : '';
    const dft = (c.dflt_value != null) ? ` DEFAULT ${c.dflt_value}` : '';
    const chk = perColCheck.get(c.name) ? ` CHECK(${perColCheck.get(c.name)})` : '';
    return `${escapeIdent(c.name)}${typ ? ' ' + typ : ''}${nn}${pkd}${dft}${chk}`;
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
      (m) => hasAutoInc ? `${m} AUTOINCREMENT` : m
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
