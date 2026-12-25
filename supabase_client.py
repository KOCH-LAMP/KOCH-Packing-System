"""
Supabase PostgreSQL Integration & Auto-Sync Engine for LAMP Packing System
Provides real-time cloud synchronization between local SQLite and Supabase PostgreSQL.
Ensures zero data loss, offline resilience on factory floor, and real-time cloud backup.
"""

import os
import threading
import time
import datetime
import sqlite3

try:
    import psycopg2
    from psycopg2 import extras
    HAS_PSYCOPG2 = True
except ImportError:
    HAS_PSYCOPG2 = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SQLITE_DB_PATH = "/tmp/lamp_system.db" if os.environ.get("RENDER") else os.path.join(BASE_DIR, "lamp_system.db")

# Default Supabase PostgreSQL Pooler URI (IPv4 compatible, Port 5432 session or 6543 transaction)
DEFAULT_SUPABASE_URL = "postgresql://postgres.wwqijexgkicowmzvwqvy:KOCH-LAMP123@aws-0-ap-southeast-1.pooler.supabase.com:5432/postgres"

SUPABASE_URL = os.environ.get("SUPABASE_DB_URL") or os.environ.get("DATABASE_URL") or DEFAULT_SUPABASE_URL

# In case someone passes direct 'db.xxx.supabase.co:5432' which has IPv6 resolution issues on Windows,
# automatically convert to pooler host if needed:
if "db.wwqijexgkicowmzvwqvy.supabase.co" in SUPABASE_URL:
    SUPABASE_URL = SUPABASE_URL.replace("db.wwqijexgkicowmzvwqvy.supabase.co", "aws-0-ap-southeast-1.pooler.supabase.com")
    if "postgres:" in SUPABASE_URL and "postgres.wwqijexgkicowmzvwqvy" not in SUPABASE_URL:
        SUPABASE_URL = SUPABASE_URL.replace("postgres:", "postgres.wwqijexgkicowmzvwqvy:", 1)

# Global status tracking
_last_sync_time = None
_last_sync_status = "Not initialized"
_sync_lock = threading.Lock()
_pg_tombstone_initialized = False
_SYNC_LOCK_FILE = "/tmp/.lamp_supabase_sync.lock" if os.environ.get("RENDER") else os.path.join(BASE_DIR, ".supabase_sync.lock")


def _get_sqlite_conn(timeout=30):
    """Opens SQLite with busy_timeout (uses standard DELETE journal to avoid WAL -shm disk I/O errors on Render/OneDrive)."""
    conn = sqlite3.connect(SQLITE_DB_PATH, timeout=timeout)
    try:
        conn.execute("PRAGMA busy_timeout=30000;")
    except Exception:
        pass
    return conn


def _chunked(items, size=500):
    lst = list(items)
    for i in range(0, len(lst), size):
        yield lst[i:i + size]


def _sync_sqlite_sequences(s_cur):
    """
    Advances SQLite AUTOINCREMENT sequence for pack_scans past both
    MAX(pack_scans.id) AND MAX(deleted_pack_scans.id).
    Prevents newly scanned items from ever receiving a tombstoned or historical ID.
    """
    try:
        s_cur.execute("SELECT COALESCE(MAX(id), 0) FROM pack_scans;")
        max_ps = s_cur.fetchone()[0] or 0
        s_cur.execute("SELECT COALESCE(MAX(id), 0) FROM deleted_pack_scans;")
        max_del = s_cur.fetchone()[0] or 0
        safe_seq = max(max_ps, max_del)
        if safe_seq > 0:
            s_cur.execute("SELECT seq FROM sqlite_sequence WHERE name = 'pack_scans';")
            row = s_cur.fetchone()
            if row is None:
                s_cur.execute("INSERT INTO sqlite_sequence (name, seq) VALUES ('pack_scans', ?);", (safe_seq,))
            elif (row[0] or 0) < safe_seq:
                s_cur.execute("UPDATE sqlite_sequence SET seq = ? WHERE name = 'pack_scans';", (safe_seq,))
    except Exception as e:
        print(f"[SupabaseClient] Notice updating sqlite_sequence: {e}")


class _CrossProcessSyncLock:
    """Thread + cross-process file lock so multi-worker Gunicorn servers never collide during sync."""
    def __init__(self, lock_path=_SYNC_LOCK_FILE, blocking=True):
        self.lock_path = lock_path
        self.blocking = blocking
        self._fh = None
        self.acquired = False

    def __enter__(self):
        if not _sync_lock.acquire(blocking=self.blocking):
            self.acquired = False
            return self
        try:
            self._fh = open(self.lock_path, "a+")
            if os.name != "nt":
                import fcntl
                flags = fcntl.LOCK_EX if self.blocking else (fcntl.LOCK_EX | fcntl.LOCK_NB)
                fcntl.flock(self._fh.fileno(), flags)
            self.acquired = True
        except BlockingIOError:
            self.acquired = False
            try:
                if self._fh:
                    self._fh.close()
                    self._fh = None
            except Exception:
                pass
            _sync_lock.release()
        except Exception:
            self.acquired = True
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if not self.acquired:
            return
        try:
            if self._fh:
                if os.name != "nt":
                    import fcntl
                    fcntl.flock(self._fh.fileno(), fcntl.LOCK_UN)
                self._fh.close()
                self._fh = None
        except Exception:
            pass
        finally:
            self.acquired = False
            _sync_lock.release()


def _ensure_pg_deleted_pack_scans(p_cur):
    """Ensures public.deleted_pack_scans exists on Supabase with RLS enabled and public API access denied."""
    if _pg_tombstone_initialized:
        return
    p_cur.execute("""
        SELECT rowsecurity
        FROM pg_tables
        WHERE schemaname = 'public' AND tablename = 'deleted_pack_scans';
    """)
    row = p_cur.fetchone()
    if row and row[0]:
        return
    p_cur.execute("""
        CREATE TABLE IF NOT EXISTS public.deleted_pack_scans (
            id BIGINT PRIMARY KEY,
            deleted_at TEXT
        );
        ALTER TABLE public.deleted_pack_scans ENABLE ROW LEVEL SECURITY;
        DO $$
        BEGIN
            IF EXISTS (SELECT 1 FROM pg_roles WHERE rolname = 'anon')
               AND EXISTS (SELECT 1 FROM pg_roles WHERE rolname = 'authenticated') THEN
                IF NOT EXISTS (
                    SELECT 1 FROM pg_policies
                    WHERE schemaname = 'public'
                      AND tablename = 'deleted_pack_scans'
                      AND policyname = 'Deny direct public API access'
                ) THEN
                    CREATE POLICY "Deny direct public API access"
                        ON public.deleted_pack_scans
                        FOR ALL
                        TO anon, authenticated
                        USING (false)
                        WITH CHECK (false);
                END IF;
                REVOKE ALL ON TABLE public.deleted_pack_scans FROM anon, authenticated;
            END IF;
        END $$;
    """)


def get_supabase_conn(timeout=6, statement_timeout_ms=25000):
    """Establishes a connection to Supabase PostgreSQL with statement timeout and TCP keepalives."""
    if not HAS_PSYCOPG2:
        raise RuntimeError("psycopg2-binary is not installed")
    return psycopg2.connect(
        SUPABASE_URL,
        connect_timeout=timeout,
        keepalives=1,
        keepalives_idle=15,
        keepalives_interval=5,
        keepalives_count=3,
        options=f"-c statement_timeout={int(statement_timeout_ms)}",
    )


def test_supabase_connection():
    """Tests connection to Supabase and returns (is_ok, message)."""
    if not HAS_PSYCOPG2:
        return False, "psycopg2 library not available"
    try:
        conn = get_supabase_conn(timeout=5)
        cur = conn.cursor()
        cur.execute("SELECT 1;")
        cur.close()
        conn.close()
        return True, "เชื่อมต่อ Supabase สำเร็จ (Connected)"
    except Exception as e:
        return False, f"เชื่อมต่อไม่ได้: {str(e)}"


def get_sync_status():
    """Returns the current synchronization status and record counts."""
    global _last_sync_time, _last_sync_status, _pg_tombstone_initialized

    status = {
        "configured": bool(SUPABASE_URL),
        "connected": False,
        "message": "",
        "local": {"receive_batches": 0, "pack_scans": 0},
        "cloud": {"receive_batches": 0, "pack_scans": 0},
        "in_sync": False,
        "last_sync": _last_sync_time.strftime("%Y-%m-%d %H:%M:%S") if _last_sync_time else "-",
        "last_status": _last_sync_status
    }

    # 1. Local counts
    try:
        s_conn = _get_sqlite_conn(timeout=10)
        s_cur = s_conn.cursor()
        s_cur.execute("SELECT COUNT(*) FROM receive_batches;")
        status["local"]["receive_batches"] = s_cur.fetchone()[0]
        s_cur.execute("SELECT COUNT(*) FROM pack_scans;")
        status["local"]["pack_scans"] = s_cur.fetchone()[0]
        s_conn.close()
    except Exception as e:
        status["message"] = f"Local DB error: {e}"
        return status

    # 2. Cloud counts
    try:
        p_conn = get_supabase_conn(timeout=5)
        p_cur = p_conn.cursor()
        p_cur.execute("SELECT COUNT(*) FROM receive_batches;")
        status["cloud"]["receive_batches"] = p_cur.fetchone()[0]
        p_cur.execute("SELECT COUNT(*) FROM pack_scans;")
        status["cloud"]["pack_scans"] = p_cur.fetchone()[0]
        p_conn.close()

        status["connected"] = True
        status["in_sync"] = (
            status["local"]["receive_batches"] == status["cloud"]["receive_batches"] and
            status["local"]["pack_scans"] == status["cloud"]["pack_scans"]
        )
        status["message"] = "ข้อมูลตรงกัน 100%" if status["in_sync"] else "มียอดต่างกัน รอการซิงค์"
    except Exception as e:
        status["connected"] = False
        status["message"] = f"Cloud connection failed: {e}"

    return status


def sync_all(direction="bidirectional", blocking=True):
    """
    Synchronizes receive_batches and pack_scans between SQLite and Supabase.
    direction: 'bidirectional', 'push_to_cloud', or 'pull_from_cloud'
    """
    global _last_sync_time, _last_sync_status, _pg_tombstone_initialized

    with _CrossProcessSyncLock(blocking=blocking) as lock:
        if not lock.acquired:
            return {
                "success": True,
                "skipped": True,
                "message": "ซิงค์กำลังทำงานอยู่ในโปรเซสอื่น"
            }
        s_conn = None
        p_conn = None
        try:
            s_conn = _get_sqlite_conn(timeout=30)
            s_conn.row_factory = sqlite3.Row
            s_cur = s_conn.cursor()

            p_conn = get_supabase_conn(timeout=10, statement_timeout_ms=60000)
            p_cur = p_conn.cursor()

            pushed_batches = 0
            pushed_scans = 0
            pulled_batches = 0
            pulled_scans = 0

            # ------------------------------------------------------------------
            # 1. Sync receive_batches (Deduplicated by GRN)
            # ------------------------------------------------------------------
            s_cur.execute("SELECT id, grn FROM receive_batches;")
            local_rb_rows = s_cur.fetchall()
            local_rb_grns = set(r[1] for r in local_rb_rows if r[1])
            local_rb_ids = set(r[0] for r in local_rb_rows)

            if not local_rb_rows and direction in ("bidirectional", "pull_from_cloud"):
                # Fast cold-start path: single query pull without passing huge ANY(%s) array
                p_cur.execute("""
                    SELECT timestamp, grn, receive_date, invoice_no, po_no, line, 
                           part_no, part_name, qty_received, kanban, lot, rack_no, raw_scan 
                    FROM receive_batches;
                """)
                rows_to_pull = p_cur.fetchall()
                if rows_to_pull:
                    s_cur.executemany("""
                        INSERT INTO receive_batches 
                        (timestamp, grn, receive_date, invoice_no, po_no, line, 
                         part_no, part_name, qty_received, kanban, lot, rack_no, raw_scan)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT (grn) DO UPDATE SET
                            timestamp = EXCLUDED.timestamp,
                            receive_date = EXCLUDED.receive_date,
                            invoice_no = EXCLUDED.invoice_no,
                            po_no = EXCLUDED.po_no,
                            line = EXCLUDED.line,
                            part_no = EXCLUDED.part_no,
                            part_name = EXCLUDED.part_name,
                            qty_received = EXCLUDED.qty_received,
                            kanban = EXCLUDED.kanban,
                            lot = EXCLUDED.lot,
                            rack_no = EXCLUDED.rack_no,
                            raw_scan = EXCLUDED.raw_scan;
                    """, rows_to_pull)
                    s_conn.commit()
                    pulled_batches = len(rows_to_pull)
            else:
                p_cur.execute("SELECT id, grn FROM receive_batches;")
                cloud_rb_rows = p_cur.fetchall()
                cloud_rb_grns = set(r[1] for r in cloud_rb_rows if r[1])
                cloud_rb_ids = set(r[0] for r in cloud_rb_rows)

                # Push missing to cloud
                if direction in ("bidirectional", "push_to_cloud"):
                    missing_in_cloud_ids = [
                        r[0] for r in local_rb_rows 
                        if (r[1] and r[1] not in cloud_rb_grns) or (not r[1] and r[0] not in cloud_rb_ids)
                    ]
                    if missing_in_cloud_ids:
                        rows_to_push = []
                        for chunk in _chunked(missing_in_cloud_ids, 500):
                            placeholders = ",".join("?" for _ in chunk)
                            s_cur.execute(f"""
                                SELECT timestamp, grn, receive_date, invoice_no, po_no, line, 
                                       part_no, part_name, qty_received, kanban, lot, rack_no, raw_scan 
                                FROM receive_batches WHERE id IN ({placeholders})
                            """, chunk)
                            rows_to_push.extend(s_cur.fetchall())
                        if rows_to_push:
                            p_sql = """
                                INSERT INTO receive_batches 
                                (timestamp, grn, receive_date, invoice_no, po_no, line, 
                                 part_no, part_name, qty_received, kanban, lot, rack_no, raw_scan)
                                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                                ON CONFLICT (grn) WHERE (grn IS NOT NULL AND grn <> '') DO UPDATE SET
                                    timestamp = EXCLUDED.timestamp,
                                    receive_date = EXCLUDED.receive_date,
                                    invoice_no = EXCLUDED.invoice_no,
                                    po_no = EXCLUDED.po_no,
                                    line = EXCLUDED.line,
                                    part_no = EXCLUDED.part_no,
                                    part_name = EXCLUDED.part_name,
                                    qty_received = EXCLUDED.qty_received,
                                    kanban = EXCLUDED.kanban,
                                    lot = EXCLUDED.lot,
                                    rack_no = EXCLUDED.rack_no,
                                    raw_scan = EXCLUDED.raw_scan;
                            """
                            extras.execute_batch(p_cur, p_sql, [tuple(r) for r in rows_to_push])
                            pushed_batches = len(rows_to_push)

                # Pull missing to local
                if direction in ("bidirectional", "pull_from_cloud"):
                    missing_in_local_ids = [
                        r[0] for r in cloud_rb_rows 
                        if (r[1] and r[1] not in local_rb_grns) or (not r[1] and r[0] not in local_rb_ids)
                    ]
                    if missing_in_local_ids:
                        p_cur.execute("""
                            SELECT timestamp, grn, receive_date, invoice_no, po_no, line, 
                                   part_no, part_name, qty_received, kanban, lot, rack_no, raw_scan 
                            FROM receive_batches WHERE id = ANY(%s)
                        """, (missing_in_local_ids,))
                        rows_to_pull = p_cur.fetchall()
                        if rows_to_pull:
                            s_cur.executemany("""
                                INSERT INTO receive_batches 
                                (timestamp, grn, receive_date, invoice_no, po_no, line, 
                                 part_no, part_name, qty_received, kanban, lot, rack_no, raw_scan)
                                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                                ON CONFLICT (grn) DO UPDATE SET
                                    timestamp = EXCLUDED.timestamp,
                                    receive_date = EXCLUDED.receive_date,
                                    invoice_no = EXCLUDED.invoice_no,
                                    po_no = EXCLUDED.po_no,
                                    line = EXCLUDED.line,
                                    part_no = EXCLUDED.part_no,
                                    part_name = EXCLUDED.part_name,
                                    qty_received = EXCLUDED.qty_received,
                                    kanban = EXCLUDED.kanban,
                                    lot = EXCLUDED.lot,
                                    rack_no = EXCLUDED.rack_no,
                                    raw_scan = EXCLUDED.raw_scan;
                            """, rows_to_pull)
                            s_conn.commit()
                            pulled_batches = len(rows_to_pull)

            # ------------------------------------------------------------------
            # 2. Sync deleted_pack_scans (Tombstones - prevents resurrecting deleted scans)
            # ------------------------------------------------------------------
            s_cur.execute("""
                CREATE TABLE IF NOT EXISTS deleted_pack_scans (
                    id INTEGER PRIMARY KEY,
                    deleted_at TEXT
                );
            """)
            _ensure_pg_deleted_pack_scans(p_cur)

            s_cur.execute("SELECT id FROM deleted_pack_scans;")
            local_del_ids = set(r[0] for r in s_cur.fetchall())

            p_cur.execute("SELECT id FROM deleted_pack_scans;")
            cloud_del_ids = set(r[0] for r in p_cur.fetchall())

            now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            # Push tombstones to cloud
            missing_in_cloud_del = local_del_ids - cloud_del_ids
            if missing_in_cloud_del:
                del_tuples = [(did, now_str) for did in missing_in_cloud_del]
                extras.execute_batch(
                    p_cur,
                    "INSERT INTO deleted_pack_scans (id, deleted_at) VALUES (%s, %s) ON CONFLICT (id) DO NOTHING",
                    del_tuples
                )
                p_cur.execute("DELETE FROM pack_scans WHERE id = ANY(%s)", (list(missing_in_cloud_del),))

            # Pull tombstones to local
            missing_in_local_del = cloud_del_ids - local_del_ids
            if missing_in_local_del:
                s_del_tuples = [(did, now_str) for did in missing_in_local_del]
                s_cur.executemany(
                    "INSERT OR IGNORE INTO deleted_pack_scans (id, deleted_at) VALUES (?, ?)",
                    s_del_tuples
                )
                for chunk in _chunked(missing_in_local_del, 500):
                    del_placeholders = ",".join("?" for _ in chunk)
                    s_cur.execute(f"DELETE FROM pack_scans WHERE id IN ({del_placeholders})", chunk)
                s_conn.commit()

            all_del_ids = local_del_ids | cloud_del_ids

            # Ensure any tombstoned record is cleaned from pack_scans on both sides
            if all_del_ids:
                p_cur.execute("DELETE FROM pack_scans WHERE id = ANY(%s)", (list(all_del_ids),))
                for chunk in _chunked(all_del_ids, 500):
                    del_p = ",".join("?" for _ in chunk)
                    s_cur.execute(f"DELETE FROM pack_scans WHERE id IN ({del_p})", chunk)
                s_conn.commit()

            # ------------------------------------------------------------------
            # 3. Sync pack_scans (Excluding tombstones, and syncing qty/rack updates)
            # ------------------------------------------------------------------
            s_cur.execute("SELECT id, qty, rack_no, timestamp FROM pack_scans;")
            local_ps_map = {r[0]: (r[1], r[2], str(r[3] or "")) for r in s_cur.fetchall() if r[0] not in all_del_ids}
            local_ps_ids = set(local_ps_map.keys())

            if not local_ps_ids and direction in ("bidirectional", "pull_from_cloud"):
                # Fast cold-start path: single query pull without passing 13,000+ IDs in ANY(%s)
                p_cur.execute("""
                    SELECT id, timestamp, invoice_no, po_no, line, part_scan, 
                           part_no, part_name, box_scan, box_expected, is_box_valid, 
                           rack_no, qty, remark 
                    FROM pack_scans;
                """)
                rows_to_pull = [r for r in p_cur.fetchall() if r[0] not in all_del_ids]
                if rows_to_pull:
                    s_cur.executemany("""
                        INSERT OR REPLACE INTO pack_scans 
                        (id, timestamp, invoice_no, po_no, line, part_scan, 
                         part_no, part_name, box_scan, box_expected, is_box_valid, 
                         rack_no, qty, remark)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, rows_to_pull)
                    s_conn.commit()
                    pulled_scans = len(rows_to_pull)
            else:
                p_cur.execute("SELECT id, qty, rack_no, timestamp FROM pack_scans;")
                cloud_ps_map = {r[0]: (r[1], r[2], str(r[3] or "")) for r in p_cur.fetchall() if r[0] not in all_del_ids}
                cloud_ps_ids = set(cloud_ps_map.keys())

                # Push missing to cloud
                if direction in ("bidirectional", "push_to_cloud"):
                    missing_in_cloud_ps = (local_ps_ids - cloud_ps_ids) - all_del_ids
                    if missing_in_cloud_ps:
                        rows_to_push = []
                        for chunk in _chunked(missing_in_cloud_ps, 500):
                            placeholders = ",".join("?" for _ in chunk)
                            s_cur.execute(f"""
                                SELECT id, timestamp, invoice_no, po_no, line, part_scan, 
                                       part_no, part_name, box_scan, box_expected, is_box_valid, 
                                       rack_no, qty, remark 
                                FROM pack_scans WHERE id IN ({placeholders})
                            """, chunk)
                            rows_to_push.extend(s_cur.fetchall())
                        if rows_to_push:
                            p_sql = """
                                INSERT INTO pack_scans 
                                (id, timestamp, invoice_no, po_no, line, part_scan, 
                                 part_no, part_name, box_scan, box_expected, is_box_valid, 
                                 rack_no, qty, remark)
                                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                                ON CONFLICT (id) DO UPDATE SET
                                    timestamp = EXCLUDED.timestamp,
                                    invoice_no = EXCLUDED.invoice_no,
                                    po_no = EXCLUDED.po_no,
                                    line = EXCLUDED.line,
                                    part_scan = EXCLUDED.part_scan,
                                    part_no = EXCLUDED.part_no,
                                    part_name = EXCLUDED.part_name,
                                    box_scan = EXCLUDED.box_scan,
                                    box_expected = EXCLUDED.box_expected,
                                    is_box_valid = EXCLUDED.is_box_valid,
                                    rack_no = EXCLUDED.rack_no,
                                    qty = EXCLUDED.qty,
                                    remark = EXCLUDED.remark;
                            """
                            extras.execute_batch(p_cur, p_sql, [tuple(r) for r in rows_to_push])
                            pushed_scans = len(rows_to_push)

                # Pull missing to local
                if direction in ("bidirectional", "pull_from_cloud"):
                    missing_in_local_ps = (cloud_ps_ids - local_ps_ids) - all_del_ids
                    if missing_in_local_ps:
                        p_cur.execute("""
                            SELECT id, timestamp, invoice_no, po_no, line, part_scan, 
                                   part_no, part_name, box_scan, box_expected, is_box_valid, 
                                   rack_no, qty, remark 
                            FROM pack_scans WHERE id = ANY(%s)
                        """, (list(missing_in_local_ps),))
                        rows_to_pull = p_cur.fetchall()
                        if rows_to_pull:
                            s_cur.executemany("""
                                INSERT OR REPLACE INTO pack_scans 
                                (id, timestamp, invoice_no, po_no, line, part_scan, 
                                 part_no, part_name, box_scan, box_expected, is_box_valid, 
                                 rack_no, qty, remark)
                                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """, rows_to_pull)
                            s_conn.commit()
                            pulled_scans = len(rows_to_pull)

                # Bidirectional sync of updated qty or rack_no on existing records
                common_ids = (local_ps_ids & cloud_ps_ids) - all_del_ids
                for cid in common_ids:
                    l_qty, l_rack, l_ts = local_ps_map[cid]
                    c_qty, c_rack, c_ts = cloud_ps_map[cid]
                    if (l_qty, l_rack) != (c_qty, c_rack):
                        if l_ts >= c_ts:
                            # Local is newer: push update to cloud
                            p_cur.execute(
                                "UPDATE pack_scans SET qty = %s, rack_no = %s, timestamp = %s WHERE id = %s",
                                (l_qty, l_rack, l_ts, cid)
                            )
                        else:
                            # Cloud is newer: pull update to local
                            s_cur.execute(
                                "UPDATE pack_scans SET qty = ?, rack_no = ?, timestamp = ? WHERE id = ?",
                                (c_qty, c_rack, c_ts, cid)
                            )
            # Advance SQLite autoincrement sequence past both pack_scans AND deleted_pack_scans max IDs
            _sync_sqlite_sequences(s_cur)
            s_conn.commit()

            # Fix sequences in postgres (must be >= MAX of both pack_scans and deleted_pack_scans)
            p_cur.execute("""
                SELECT setval('receive_batches_id_seq', COALESCE((SELECT MAX(id) FROM receive_batches), 1), true);
                SELECT setval(
                    'pack_scans_id_seq',
                    GREATEST(
                        COALESCE((SELECT MAX(id) FROM pack_scans), 1),
                        COALESCE((SELECT MAX(id) FROM deleted_pack_scans), 1)
                    ),
                    true
                );
            """)

            p_conn.commit()
            _pg_tombstone_initialized = True

            _last_sync_time = datetime.datetime.now()
            _last_sync_status = f"สำเร็จ (ส่งขึ้นคลาวด์: {pushed_scans + pushed_batches}, ดึงลงมา: {pulled_scans + pulled_batches})"
            return {
                "success": True,
                "pushed_batches": pushed_batches,
                "pushed_scans": pushed_scans,
                "pulled_batches": pulled_batches,
                "pulled_scans": pulled_scans,
                "message": _last_sync_status
            }

        except Exception as e:
            _last_sync_status = f"ผิดพลาด: {str(e)}"
            return {
                "success": False,
                "error": str(e),
                "message": _last_sync_status
            }
        finally:
            try:
                if p_conn is not None:
                    p_conn.close()
            except Exception:
                pass
            try:
                if s_conn is not None:
                    s_conn.close()
            except Exception:
                pass


def async_push_pack_scan(scan_dict):
    """Asynchronously pushes a newly recorded pack scan to Supabase without blocking caller."""
    def _worker():
        try:
            conn = get_supabase_conn(timeout=4)
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO pack_scans (
                    id, timestamp, invoice_no, po_no, line, part_scan, part_no, 
                    part_name, box_scan, box_expected, is_box_valid, rack_no, qty, remark
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                ON CONFLICT (id) DO UPDATE SET
                    timestamp = EXCLUDED.timestamp,
                    invoice_no = EXCLUDED.invoice_no,
                    po_no = EXCLUDED.po_no,
                    line = EXCLUDED.line,
                    part_scan = EXCLUDED.part_scan,
                    part_no = EXCLUDED.part_no,
                    part_name = EXCLUDED.part_name,
                    box_scan = EXCLUDED.box_scan,
                    box_expected = EXCLUDED.box_expected,
                    is_box_valid = EXCLUDED.is_box_valid,
                    rack_no = EXCLUDED.rack_no,
                    qty = EXCLUDED.qty,
                    remark = EXCLUDED.remark;
            """, (
                scan_dict.get("id"),
                scan_dict.get("timestamp"),
                scan_dict.get("invoice_no"),
                scan_dict.get("po_no"),
                scan_dict.get("line"),
                scan_dict.get("part_scan"),
                scan_dict.get("part_no"),
                scan_dict.get("part_name"),
                scan_dict.get("box_scan"),
                scan_dict.get("box_expected"),
                1 if scan_dict.get("is_box_valid") else 0,
                scan_dict.get("rack_no"),
                scan_dict.get("qty", 1),
                scan_dict.get("remark")
            ))
            conn.commit()
            conn.close()
        except Exception as e:
            # Fallback will be caught by sync_all
            pass
    threading.Thread(target=_worker, daemon=True).start()


def async_push_receive_batch(batch_dict):
    """Asynchronously pushes a newly recorded receive batch to Supabase."""
    def _worker():
        try:
            conn = get_supabase_conn(timeout=4)
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO receive_batches (
                    timestamp, grn, receive_date, invoice_no, po_no, line, 
                    part_no, part_name, qty_received, kanban, lot, rack_no, raw_scan
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                ON CONFLICT (grn) WHERE (grn IS NOT NULL AND grn <> '') DO UPDATE SET
                    timestamp = EXCLUDED.timestamp,
                    receive_date = EXCLUDED.receive_date,
                    invoice_no = EXCLUDED.invoice_no,
                    po_no = EXCLUDED.po_no,
                    line = EXCLUDED.line,
                    part_no = EXCLUDED.part_no,
                    part_name = EXCLUDED.part_name,
                    qty_received = EXCLUDED.qty_received,
                    kanban = EXCLUDED.kanban,
                    lot = EXCLUDED.lot,
                    rack_no = EXCLUDED.rack_no,
                    raw_scan = EXCLUDED.raw_scan;
            """, (
                batch_dict.get("timestamp"),
                batch_dict.get("grn"),
                batch_dict.get("receive_date"),
                batch_dict.get("invoice_no"),
                batch_dict.get("po_no"),
                batch_dict.get("line"),
                batch_dict.get("part_no"),
                batch_dict.get("part_name"),
                batch_dict.get("qty_received"),
                batch_dict.get("kanban"),
                batch_dict.get("lot"),
                batch_dict.get("rack_no"),
                batch_dict.get("raw_scan")
            ))
            conn.commit()
            conn.close()
        except Exception as e:
            pass
    threading.Thread(target=_worker, daemon=True).start()


def record_deleted_pack_scans(scan_ids):
    """
    Permanently records deleted scan IDs into deleted_pack_scans tombstone table
    in both local SQLite and Supabase PostgreSQL, and deletes them from pack_scans.
    Guarantees that deleted scans will NEVER be restored by auto-sync.
    """
    if not scan_ids:
        return
    clean_ids = []
    for x in scan_ids:
        try:
            clean_ids.append(int(x))
        except (ValueError, TypeError):
            pass
    if not clean_ids:
        return

    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # 1. Local SQLite
    try:
        s_conn = _get_sqlite_conn(timeout=15)
        s_cur = s_conn.cursor()
        s_cur.execute("""
            CREATE TABLE IF NOT EXISTS deleted_pack_scans (
                id INTEGER PRIMARY KEY,
                deleted_at TEXT
            );
        """)
        s_cur.executemany(
            "INSERT OR IGNORE INTO deleted_pack_scans (id, deleted_at) VALUES (?, ?)",
            [(x, now_str) for x in clean_ids]
        )
        for chunk in _chunked(clean_ids, 500):
            placeholders = ",".join("?" for _ in chunk)
            s_cur.execute(f"DELETE FROM pack_scans WHERE id IN ({placeholders})", chunk)
        _sync_sqlite_sequences(s_cur)
        s_conn.commit()
        s_conn.close()
    except Exception as e:
        print(f"[SupabaseClient] Error recording tombstones in SQLite: {e}")

    # 2. Supabase Cloud (async worker)
    def _worker():
        global _pg_tombstone_initialized
        try:
            p_conn = get_supabase_conn(timeout=5)
            p_cur = p_conn.cursor()
            _ensure_pg_deleted_pack_scans(p_cur)
            extras.execute_batch(
                p_cur,
                "INSERT INTO deleted_pack_scans (id, deleted_at) VALUES (%s, %s) ON CONFLICT (id) DO NOTHING",
                [(x, now_str) for x in clean_ids]
            )
            p_cur.execute("DELETE FROM pack_scans WHERE id = ANY(%s)", (clean_ids,))
            p_conn.commit()
            _pg_tombstone_initialized = True
            p_conn.close()
        except Exception as e:
            print(f"[SupabaseClient] Error recording tombstones in Supabase: {e}")

    threading.Thread(target=_worker, daemon=True).start()


def async_delete_pack_scan(scan_id):
    """Asynchronously deletes a scan in Supabase and records tombstone."""
    record_deleted_pack_scans([scan_id])


def async_delete_receive_batch(batch_id):
    """Asynchronously deletes a receive batch in Supabase."""
    def _worker():
        try:
            conn = get_supabase_conn(timeout=4)
            cur = conn.cursor()
            cur.execute("DELETE FROM receive_batches WHERE id = %s;", (batch_id,))
            conn.commit()
            conn.close()
        except Exception:
            pass
    threading.Thread(target=_worker, daemon=True).start()


def ensure_initial_sync(force=False):
    """
    Ensures local SQLite is hydrated from Supabase immediately on startup
    (critical for Render Free Tier cold starts where SQLite starts empty).
    Safe across multi-worker Gunicorn processes via _CrossProcessSyncLock.
    """
    try:
        if not force:
            s_conn = _get_sqlite_conn(timeout=10)
            s_cur = s_conn.cursor()
            s_cur.execute("SELECT COUNT(*) FROM receive_batches;")
            rb_cnt = s_cur.fetchone()[0] or 0
            s_cur.execute("SELECT COUNT(*) FROM pack_scans;")
            ps_cnt = s_cur.fetchone()[0] or 0
            _sync_sqlite_sequences(s_cur)
            s_conn.commit()
            s_conn.close()
            if rb_cnt > 0 and ps_cnt > 0:
                return {"success": True, "skipped": True, "message": "Local DB already populated"}
        return sync_all(direction="pull_from_cloud")
    except Exception as e:
        print(f"[SupabaseClient] Initial sync notice: {e}")
        return {"success": False, "error": str(e)}


def start_background_sync(interval_sec=60):
    """Starts a background periodic auto-sync worker thread with immediate non-blocking initial hydration."""
    def _worker():
        # Run immediate sync right away (do NOT wait 45s on cold start!)
        try:
            sync_all(direction="bidirectional", blocking=False)
        except Exception:
            pass
        while True:
            time.sleep(interval_sec)
            try:
                sync_all(direction="bidirectional", blocking=False)
            except Exception:
                pass
    t = threading.Thread(target=_worker, daemon=True, name="SupabaseAutoSyncWorker")
    t.start()
    return t


def trigger_sync():
    """Triggers an immediate background synchronization."""
    t = threading.Thread(target=sync_all, kwargs={"direction": "bidirectional"}, daemon=True)
    t.start()
    return t

