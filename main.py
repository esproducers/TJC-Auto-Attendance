import os
os.environ["OPENCV_LOG_LEVEL"] = "SILENT"
import cv2
import sqlite3
import pickle
import shutil
import zipfile
import json
import numpy as np
import pandas as pd
import time
import uuid
import threading
from datetime import datetime, date
import insightface
from PIL import Image

COLOR_CYAN = (255, 255, 0) # BGR


class InsightFaceAttendance:
    def _create_video_capture(self, source):
        if isinstance(source, str) and source.isdigit():
            source = int(source)
        if isinstance(source, str):
            os.environ["OPENCV_FFMPEG_CAPTURE_OPTIONS"] = "rtsp_flags;tcp"
            cap = cv2.VideoCapture(source)
            if cap.isOpened(): return cap
            cap = cv2.VideoCapture(source, cv2.CAP_FFMPEG)
            if cap.isOpened(): return cap
            if ":554" in source:
                alt_url = source.replace(":554", "")
                cap = cv2.VideoCapture(alt_url, cv2.CAP_FFMPEG)
                if cap.isOpened(): return cap
            return cap
        else:
            return cv2.VideoCapture(source)

    def __init__(self, camera_id=0, face_dir="registered_faces",
                 db_path="database/attendance.db",
                 cache_file="cache/church_faces_insight.pkl",
                 process_width=640,
                 flip_mode=0):
        self.face_dir    = face_dir
        self.db_path     = db_path
        self._face_cache_lock = threading.RLock()
        self._face_reload_guard = threading.Lock()
        self._face_reload_pending = False
        self.cache_file  = cache_file
        self.records_dir = os.path.join("records", "attendance")
        self.unknown_dir = os.path.join("records", "unknown")

        # ⬇ NEW: guard so init_database() only runs once per session
        self._db_initialized = False

        for d in [self.face_dir,
                  os.path.dirname(self.db_path),
                  os.path.dirname(self.cache_file),
                  self.records_dir, self.unknown_dir, "reports"]:
            os.makedirs(d, exist_ok=True)

        self.current_camera_id = camera_id
        self.camera = self._create_video_capture(camera_id)
        if not self.camera.isOpened():
            print(f"[WARN] Unable to open initial camera stream: {camera_id}")

        if isinstance(camera_id, int) or (isinstance(camera_id, str) and camera_id.isdigit()):
            try:
                fourcc = cv2.VideoWriter_fourcc('M','J','P','G')
                self.camera.set(cv2.CAP_PROP_FOURCC, fourcc)
            except Exception:
                pass

        try:
            w = int(self.camera.get(cv2.CAP_PROP_FRAME_WIDTH))
            h = int(self.camera.get(cv2.CAP_PROP_FRAME_HEIGHT))
            if w <= 0 or h <= 0: w, h = 640, 480
        except Exception: w, h = 640, 480

        print(f"[CAM] Camera Resolution: {w}x{h}")
        self.process_width = process_width
        self.original_width = w
        self.original_height = h
        self.flip_mode = flip_mode

        self.face_app = None
        self.is_prepared = False

        self.active_session_id  = None
        self.session_captured_ids = set()
        self.session_captured_names = set()
        self.session_unknown_encodings = []
        self.pending_unknowns = {}
        self.frame_count = 0
        self.process_every_n_frames = 5

        self.bright_light_mode = False
        self.bright_light_params = {
            "gain": 1.0, "contrast": 1.0, "saturation": 1.0, "white_balance": 0.0
        }

        self.known_face_encodings = []
        self.known_face_names = []
        self.known_face_ids = []
        self.known_matrix = np.empty((0, 512), dtype=np.float32)
        self.known_member_meta = {}

    # ---------- 背光补偿 ----------
    def set_bright_light_mode(self, enabled: bool):
        self.bright_light_mode = enabled
        print(f"[CAM] 背光补偿模式: {'ENABLED' if enabled else 'DISABLED'}")

    def set_bright_light_params(self, params: dict):
        if hasattr(self, 'bright_light_params') and isinstance(params, dict):
            self.bright_light_params.update(params)

    def apply_smart_bright_light_compensation(self, frame):
        if frame is None or not self.bright_light_mode:
            return frame
        try:
            hsv = cv2.cvtColor(frame, cv2.COLOR_BGR2HSV)
            h, s, v = cv2.split(hsv)
            mean_val = np.mean(v)
            if mean_val < 80:
                v_float = v.astype(np.float32) / 255.0
                v_corrected = np.power(v_float, 0.6) * 255.0
                v = np.clip(v_corrected, 0, 255).astype(np.uint8)
            enhanced = cv2.merge((h, s, v))
            return cv2.cvtColor(enhanced, cv2.COLOR_HSV2BGR)
        except Exception:
            return frame

    def switch_camera(self, camera_id):
        if hasattr(self, 'camera') and self.camera:
            self.camera.release()
        self.current_camera_id = camera_id
        self.camera = self._create_video_capture(camera_id)
        if not self.camera.isOpened():
            print(f"[CAM ERROR] Failed to open camera stream: {camera_id}")
            return False
        if isinstance(camera_id, int) or (isinstance(camera_id, str) and camera_id.isdigit()):
            try:
                fourcc = cv2.VideoWriter_fourcc('M','J','P','G')
                self.camera.set(cv2.CAP_PROP_FOURCC, fourcc)
            except Exception:
                pass
        try:
            w = int(self.camera.get(cv2.CAP_PROP_FRAME_WIDTH))
            h = int(self.camera.get(cv2.CAP_PROP_FRAME_HEIGHT))
            if w <= 0 or h <= 0: w, h = 640, 480
            print(f"[CAM] 切换摄像头分辨率: {w}x{h}")
            self.original_width = w
            self.original_height = h
        except Exception:
            pass
        if self.bright_light_mode:
            self.set_bright_light_mode(True)
        return True

    def prepare(self, ctx_id=-1, det_size=(320, 320)):
        if self.face_app is None:
            self.face_app = insightface.app.FaceAnalysis(
                name='buffalo_l', root='./models',
                allowed_modules=['detection', 'recognition'],
                providers=['CPUExecutionProvider']
            )
        self.face_app.prepare(ctx_id=ctx_id, det_size=det_size)
        self.is_prepared = True

        self.known_face_encodings = []
        self.known_face_names     = []
        self.known_face_ids       = []
        self.init_database()           # ⬇ idempotent now
        self.load_known_faces()

    # ── Face cache ────────────────────────────────────────────────────────────
    def _load_known_faces_impl(self, force_rebuild=False):
        if not os.path.exists(self.face_dir):
            os.makedirs(self.face_dir, exist_ok=True)

        current_files = {f: os.path.getmtime(os.path.join(self.face_dir, f))
                         for f in os.listdir(self.face_dir)
                         if f.lower().endswith(('.jpg', '.jpeg', '.png'))}

        active_member_codes = set()
        all_db_member_codes = set()
        if os.path.exists(self.db_path):
            try:
                conn = sqlite3.connect(self.db_path)
                rows = conn.execute("SELECT member_code, is_disabled FROM members").fetchall()
                conn.close()
                for code, dis in rows:
                    if code:
                        all_db_member_codes.add(code)
                        if not dis:
                            active_member_codes.add(code)
            except Exception as e:
                print(f"[CACHE] DB active members query error: {e}")

        for fn in list(current_files.keys()):
            stem = os.path.splitext(fn)[0]
            p_id = stem.split('_', 1)[0] if '_' in stem else stem
            if all_db_member_codes and p_id and p_id not in all_db_member_codes:
                try:
                    os.remove(os.path.join(self.face_dir, fn))
                    print(f"[CACHE] Removed orphan face photo: {fn}")
                    del current_files[fn]
                except Exception as e:
                    print(f"[WARN] Failed to delete orphan photo {fn}: {e}")

        cache_map = {}
        if not force_rebuild and os.path.exists(self.cache_file):
            try:
                with open(self.cache_file, 'rb') as f:
                    data = pickle.load(f)
                if isinstance(data, dict) and 'file_map' in data:
                    cache_map = data['file_map']
                elif isinstance(data, dict) and 'encodings' in data and 'names' in data and 'ids' in data:
                    legacy_names = data.get('names', [])
                    legacy_encs  = data.get('encodings', [])
                    legacy_ids   = data.get('ids', [])
                    if len(legacy_names) == len(current_files):
                        disk_fns = sorted(list(current_files.keys()))
                        for i, fn in enumerate(disk_fns):
                            cache_map[fn] = {
                                'enc': legacy_encs[i], 'name': legacy_names[i],
                                'id':  legacy_ids[i],  'mtime': current_files[fn]
                            }
            except Exception as e:
                print(f"[CACHE] Read cache error: {e}")
                cache_map = {}

        updated_map, added_count, reused_count = {}, 0, 0
        for fn, mtime in current_files.items():
            if fn in cache_map and abs(cache_map[fn].get('mtime', 0) - mtime) < 1e-3:
                updated_map[fn] = cache_map[fn]
                reused_count += 1
            else:
                stem = os.path.splitext(fn)[0]
                p_id, p_name = (stem.split('_', 1) if '_' in stem else ('', stem))
                img = cv2.imread(os.path.join(self.face_dir, fn))
                if img is not None:
                    faces = self.face_app.get(img)
                    if faces:
                        updated_map[fn] = {
                            'enc': faces[0].embedding, 'name': p_name,
                            'id': p_id, 'mtime': mtime
                        }
                        added_count += 1

        enc, names, ids = [], [], []
        for fn in sorted(updated_map.keys()):
            item = updated_map[fn]
            if not active_member_codes or item['id'] in active_member_codes:
                enc.append(item['enc'])
                names.append(item['name'])
                ids.append(item['id'])

        self.known_face_encodings = enc
        self.known_face_names     = names
        self.known_face_ids       = ids

        if enc:
            mat = np.array(enc, dtype=np.float32)
            norms = np.linalg.norm(mat, axis=1, keepdims=True)
            norms[norms == 0] = 1e-9
            self.known_matrix = mat / norms
        else:
            self.known_matrix = np.empty((0, 512), dtype=np.float32)

        self.known_member_meta = {}
        if os.path.exists(self.db_path):
            try:
                conn = sqlite3.connect(self.db_path)
                rows = conn.execute(
                    "SELECT member_code, type, title FROM members "
                    "WHERE (is_disabled = 0 OR is_disabled IS NULL)").fetchall()
                conn.close()
                for code, mtype, title in rows:
                    self.known_member_meta[code] = {
                        'type': (mtype.lower() if mtype else 'area member'),
                        'title': (title if title else '')
                    }
            except Exception as e:
                print(f"[CACHE] Metadata cache error: {e}")

        try:
            with open(self.cache_file, 'wb') as f:
                pickle.dump({
                    'encodings': enc, 'names': names, 'ids': ids,
                    'file_map': updated_map
                }, f)
        except Exception as e:
            print(f"[CACHE] Write cache error: {e}")

        if added_count > 0:
            print(f"[CACHE] Incremental update: +{added_count} new, kept {reused_count}. Total: {len(enc)}")
        else:
            print(f"[CACHE] Loaded {reused_count} faces from cache.")

    def load_known_faces(self, force_rebuild=False):
        with self._face_cache_lock:
            return self._load_known_faces_impl(force_rebuild=force_rebuild)

    def schedule_face_cache_reload(self):
        if not self._face_reload_guard.acquire(blocking=False):
            self._face_reload_pending = True
            return
        def worker():
            try:
                while True:
                    self._face_reload_pending = False
                    self.load_known_faces()
                    if not self._face_reload_pending:
                        break
            except Exception as exc:
                print(f"[CACHE] Background face-cache refresh failed: {exc}")
            finally:
                self._face_reload_guard.release()
        threading.Thread(target=worker, name="FaceCacheRefresh", daemon=True).start()

    # ── Database ──────────────────────────────────────────────────────────────
    def init_database(self):
        # ⬇ OPTIMISED: run only once per process
        if getattr(self, "_db_initialized", False):
            return
        self._db_initialized = True

        # Daily backup (unchanged, only when file doesn't exist)
        if os.path.exists(self.db_path) and os.path.getsize(self.db_path) > 0:
            try:
                backup_dir = os.path.join(os.path.dirname(self.db_path) or ".", "backups")
                os.makedirs(backup_dir, exist_ok=True)
                backup_path = os.path.join(backup_dir, f"attendance_preflight_{date.today().isoformat()}.db")
                if not os.path.exists(backup_path):
                    src = sqlite3.connect(self.db_path, timeout=15)
                    dst = sqlite3.connect(backup_path)
                    try:
                        src.execute("PRAGMA busy_timeout=15000")
                        src.backup(dst)
                    finally:
                        dst.close(); src.close()
            except Exception as backup_error:
                print(f"[BACKUP] Preflight backup warning: {backup_error}")

        conn = sqlite3.connect(self.db_path, timeout=15)
        conn.execute("PRAGMA busy_timeout=15000")
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA synchronous=NORMAL")
        c = conn.cursor()

        c.execute('''CREATE TABLE IF NOT EXISTS members (
            member_code TEXT PRIMARY KEY,
            name TEXT, type TEXT, age INTEGER,
            dob TEXT, baptism_date TEXT,
            address TEXT, email TEXT, phone TEXT,
            has_holy_spirit INTEGER,
            image_path TEXT, registration_date DATE)''')

        c.execute('''CREATE TABLE IF NOT EXISTS sessions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT, date DATE,
            start_time TIMESTAMP, end_time TIMESTAMP,
            duration_mins INTEGER,
            target_count INTEGER DEFAULT 0)''')

        c.execute('''CREATE TABLE IF NOT EXISTS attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            person_name TEXT, member_code TEXT,
            session_id INTEGER, record_image TEXT,
            check_in_time TIMESTAMP, service_date DATE,
            status TEXT DEFAULT "member")''')

        c.execute('''CREATE TABLE IF NOT EXISTS org_charts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT, year INTEGER,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)''')

        c.execute('''CREATE TABLE IF NOT EXISTS org_chart_roles (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            chart_id INTEGER, parent_role_id INTEGER,
            role_name TEXT, member_code TEXT,
            FOREIGN KEY(chart_id) REFERENCES org_charts(id))''')

        # ---- Column migrations (cheap PRAGMA checks) ----
        c.execute("PRAGMA table_info(attendance)")
        cols = [r[1] for r in c.fetchall()]
        if 'session_id' not in cols:
            c.execute("ALTER TABLE attendance ADD COLUMN session_id INTEGER")
        if 'status' not in cols:
            c.execute("ALTER TABLE attendance ADD COLUMN status TEXT DEFAULT 'member'")

        c.execute("PRAGMA table_info(members)")
        mcols = [r[1] for r in c.fetchall()]
        for col, ddl in [
            ('area',         "ALTER TABLE members ADD COLUMN area TEXT DEFAULT ''"),
            ('remark',       "ALTER TABLE members ADD COLUMN remark TEXT DEFAULT ''"),
            ('age_category', "ALTER TABLE members ADD COLUMN age_category TEXT DEFAULT ''"),
            ('title',        "ALTER TABLE members ADD COLUMN title TEXT DEFAULT ''"),
            ('reu_class',    "ALTER TABLE members ADD COLUMN reu_class TEXT DEFAULT ''"),
            ('is_disabled',  "ALTER TABLE members ADD COLUMN is_disabled INTEGER DEFAULT 0"),
            ('disable_remark', "ALTER TABLE members ADD COLUMN disable_remark TEXT DEFAULT ''"),
        ]:
            if col not in mcols:
                c.execute(ddl)

        # Indexes
        c.execute("CREATE INDEX IF NOT EXISTS idx_attendance_session_time ON attendance(session_id, check_in_time DESC)")
        c.execute("CREATE INDEX IF NOT EXISTS idx_attendance_service_date ON attendance(service_date DESC)")
        c.execute("CREATE INDEX IF NOT EXISTS idx_attendance_member_code ON attendance(member_code)")
        c.execute("CREATE INDEX IF NOT EXISTS idx_sessions_date_start ON sessions(date DESC, start_time DESC)")

        c.execute('''CREATE TABLE IF NOT EXISTS custom_field_metadata (
            field_name TEXT PRIMARY KEY, field_type TEXT,
            table_name TEXT DEFAULT 'members')''')

        c.execute('''CREATE TABLE IF NOT EXISTS master_data (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            category TEXT, item_value TEXT,
            item_order INTEGER DEFAULT 0, is_default INTEGER DEFAULT 0)''')
        c.execute("SELECT COUNT(*) FROM master_data")
        if c.fetchone()[0] == 0:
            seeds = [
                ('title', 'Brother', 1, 1), ('title', 'Sister', 2, 0),
                ('title', 'Preacher', 3, 0), ('title', 'Preceptor', 4, 0),
                ('title', 'Deacon', 5, 0), ('title', 'Deaconess', 6, 0),
                ('type', 'Area Member', 1, 1), ('type', 'Other Area Member', 2, 0),
                ('type', 'Truth Seeker', 3, 0),
                ('reu_class', 'N/A', 1, 1),
                ('reu_class', 'Junior Youth (JY)', 2, 0),
                ('reu_class', 'Upper Primary (UP)', 3, 0),
                ('reu_class', 'Lower Primary (LP)', 4, 0),
                ('age_category', 'Adult', 1, 1),
                ('age_category', 'Youth', 2, 0),
                ('age_category', 'Child', 3, 0),
                ('age_category', 'Senior', 4, 0),
            ]
            c.executemany(
                "INSERT INTO master_data (category, item_value, item_order, is_default) "
                "VALUES (?, ?, ?, ?)", seeds)

        c.execute("PRAGMA table_info(sessions)")
        scols = [r[1] for r in c.fetchall()]
        if 'target_count' not in scols:
            c.execute("ALTER TABLE sessions ADD COLUMN target_count INTEGER DEFAULT 0")
        if 'seminar_type' not in scols:
            c.execute("ALTER TABLE sessions ADD COLUMN seminar_type TEXT DEFAULT 'Other'")

        c.execute("CREATE INDEX IF NOT EXISTS idx_attendance_sid ON attendance(session_id)")
        c.execute("CREATE INDEX IF NOT EXISTS idx_attendance_time ON attendance(check_in_time DESC)")
        c.execute("CREATE INDEX IF NOT EXISTS idx_members_name ON members(name)")

        # ⬇ NEW: One-time heavy data migrations tracked by version marker
        c.execute('''CREATE TABLE IF NOT EXISTS _schema_meta (
            key TEXT PRIMARY KEY, value TEXT)''')
        row = c.execute("SELECT value FROM _schema_meta WHERE key='data_migration_v1'").fetchone()
        if not (row and row[0] == 'done'):
            try:
                c.execute("UPDATE members SET type = 'Area Member' WHERE type = 'Member' OR type = 'member'")
                c.execute("UPDATE attendance SET status = 'Area Member' WHERE status = 'Member' OR status = 'member'")
                c.execute("UPDATE members SET age_category='' WHERE dob IS NULL OR dob='' OR dob='--'")
                c.execute("INSERT OR REPLACE INTO _schema_meta (key, value) VALUES ('data_migration_v1', 'done')")
                print("[DB] One-time data migration applied.")
            except Exception as e:
                print(f"[DB] Data migration warning: {e}")

        conn.commit()
        conn.close()
        print("[DB] Schema ready.")

    # ── NEW: Pagination helpers used by app.py ────────────────────────────────
    def get_members_paginated(self, search="", offset=0, limit=10, show_disabled=False):
        conn = sqlite3.connect(self.db_path, timeout=10)
        try:
            clauses, params = [], []
            if search:
                clauses.append("(LOWER(name) LIKE LOWER(?) OR member_code LIKE ? OR phone LIKE ?)")
                like = f"%{search}%"
                params.extend([like, like, like])
            if not show_disabled:
                clauses.append("(is_disabled = 0 OR is_disabled IS NULL)")
            
            where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
            q = f"SELECT * FROM members {where} ORDER BY member_code ASC LIMIT ? OFFSET ?"
            params.extend([limit, offset])
            return pd.read_sql(q, conn, params=params)
        finally:
            conn.close()

    def get_members_total(self, search="", show_disabled=False):
        conn = sqlite3.connect(self.db_path, timeout=10)
        try:
            clauses, params = [], []
            if search:
                clauses.append("(LOWER(name) LIKE LOWER(?) OR member_code LIKE ? OR phone LIKE ?)")
                like = f"%{search}%"; params.extend([like, like, like])
            if not show_disabled:
                clauses.append("(is_disabled = 0 OR is_disabled IS NULL)")
            where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
            return conn.execute(f"SELECT COUNT(*) FROM members {where}", params).fetchone()[0]
        finally:
            conn.close()

    def get_sessions_paginated(self, offset=0, limit=10, seminar_filter=None):
        conn = sqlite3.connect(self.db_path, timeout=10)
        try:
            where, params = "", []
            if seminar_filter and seminar_filter != "All Sessions":
                if seminar_filter == "Fri & Sat":
                    where = "WHERE s.seminar_type IN ('Friday Seminar', 'Saturday Seminar')"
                else:
                    where = "WHERE s.seminar_type = ?"; params.append(seminar_filter)
            q = f"""
                SELECT s.*,
                       (SELECT COUNT(*) FROM attendance a WHERE a.session_id = s.id) AS attendee_count
                FROM sessions s {where}
                ORDER BY s.date DESC, s.start_time DESC LIMIT ? OFFSET ?
            """
            params.extend([limit, offset])
            return pd.read_sql(q, conn, params=params)
        finally:
            conn.close()

    def get_sessions_total(self, seminar_filter=None):
        conn = sqlite3.connect(self.db_path, timeout=10)
        try:
            where, params = "", []
            if seminar_filter and seminar_filter != "All Sessions":
                if seminar_filter == "Fri & Sat":
                    where = "WHERE seminar_type IN ('Friday Seminar', 'Saturday Seminar')"
                else:
                    where = "WHERE seminar_type = ?"; params.append(seminar_filter)
            return conn.execute(f"SELECT COUNT(*) FROM sessions {where}", params).fetchone()[0]
        finally:
            conn.close()

    def get_all_member_names(self):
        """Lightweight list for search / autocomplete (no image / no pandas)."""
        conn = sqlite3.connect(self.db_path, timeout=10)
        try:
            return conn.execute(
                "SELECT member_code, name FROM members "
                "WHERE (is_disabled = 0 OR is_disabled IS NULL) "
                "ORDER BY member_code").fetchall()
        finally:
            conn.close()

    # ── Members (all existing methods unchanged) ──────────────────────────────
    def get_next_member_code(self, prefix=""):
        conn = sqlite3.connect(self.db_path)
        p_str = f"{prefix}-" if prefix else ""
        if prefix:
            res = conn.execute("SELECT member_code FROM members WHERE member_code LIKE ? "
                               "ORDER BY member_code DESC LIMIT 1", (f"{prefix}-%",)).fetchone()
        else:
            res = conn.execute("SELECT member_code FROM members ORDER BY member_code DESC LIMIT 1").fetchone()
        conn.close()
        if res:
            try:
                last_code = res[0]
                if prefix and "-" in last_code:
                    num_part = last_code.split("-")[-1]
                    return f"{prefix}-{int(num_part) + 1:04d}"
                else:
                    return f"{int(last_code) + 1:04d}"
            except: pass
        return f"{prefix}-0001" if prefix else "0001"

    def bulk_export_archive(self, selected_codes, out_path, fields=None):
        if not selected_codes: return False
        temp_dir = "temp_export"
        os.makedirs(temp_dir, exist_ok=True)
        img_dir = os.path.join(temp_dir, "photos")
        os.makedirs(img_dir, exist_ok=True)
        conn = sqlite3.connect(self.db_path)
        placeholders = ",".join(["?"] * len(selected_codes))
        members = pd.read_sql(f"SELECT * FROM members WHERE member_code IN ({placeholders})",
                              conn, params=selected_codes)
        conn.close()
        if fields:
            keep = set(fields); keep.add('member_code')
            db_cols = [c for c in keep if c in members.columns]
            members = members[db_cols]
        members.to_json(os.path.join(temp_dir, "members.json"), orient="records", indent=4)
        if fields is None or 'photo' in fields:
            for _, m in members.iterrows():
                code = m['member_code']
                for fn in os.listdir(self.face_dir):
                    if fn.startswith(f"{code}_"):
                        shutil.copy(os.path.join(self.face_dir, fn), os.path.join(img_dir, fn))
                        break
        shutil.make_archive(out_path.replace(".zip", ""), 'zip', temp_dir)
        shutil.rmtree(temp_dir)
        return True

    def bulk_import_archive(self, zip_path):
        temp_dir = "temp_import"
        if os.path.exists(temp_dir): shutil.rmtree(temp_dir)
        try:
            with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                zip_ref.extractall(temp_dir)
            json_p = os.path.join(temp_dir, "members.json")
            if not os.path.exists(json_p):
                if os.path.exists(temp_dir): shutil.rmtree(temp_dir)
                return False, "Invalid sync archive: missing members.json metadata."
            with open(json_p, 'r', encoding='utf-8') as f:
                members_data = json.load(f)
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()
            c.execute("PRAGMA table_info(members)")
            db_cols = [row[1] for row in c.fetchall()]
            img_dir = os.path.join(temp_dir, "photos")
            imported_photo_map = {}
            if os.path.exists(img_dir):
                os.makedirs(self.face_dir, exist_ok=True)
                for fn in os.listdir(img_dir):
                    if fn.lower().endswith(('.jpg', '.jpeg', '.png')):
                        src_p = os.path.join(img_dir, fn)
                        dst_p = os.path.join(self.face_dir, fn)
                        shutil.copy2(src_p, dst_p)
                        stem = os.path.splitext(fn)[0]
                        p_code = stem.split('_', 1)[0] if '_' in stem else stem
                        if p_code: imported_photo_map[p_code] = dst_p
            added, updated = 0, 0
            for m in members_data:
                code = m.get('member_code')
                if not code: continue
                local_photo = imported_photo_map.get(code)
                if not local_photo and os.path.exists(self.face_dir):
                    for fn in os.listdir(self.face_dir):
                        if fn.startswith(f"{code}_") or fn.startswith(f"{code}."):
                            local_photo = os.path.join(self.face_dir, fn); break
                if local_photo: m['image_path'] = local_photo
                elif 'image_path' in m and m['image_path'] and not os.path.exists(m['image_path']):
                    bn = os.path.basename(m['image_path'])
                    cand = os.path.join(self.face_dir, bn)
                    if os.path.exists(cand): m['image_path'] = cand
                exists = c.execute("SELECT 1 FROM members WHERE member_code=?", (code,)).fetchone()
                if exists:
                    upd_fields = [col for col in db_cols if col != 'member_code' and col in m]
                    if upd_fields:
                        set_clause = ", ".join([f"{col}=?" for col in upd_fields])
                        vals = [m[col] for col in upd_fields]; vals.append(code)
                        c.execute(f"UPDATE members SET {set_clause} WHERE member_code=?", vals)
                        updated += 1
                else:
                    new_row = {}
                    for col in db_cols:
                        if col == 'member_code': new_row[col] = code
                        elif col == 'registration_date': new_row[col] = m.get('registration_date', str(date.today()))
                        elif col == 'name': new_row[col] = m.get('name', '')
                        elif col == 'type': new_row[col] = m.get('type', 'Area Member')
                        elif col == 'has_holy_spirit': new_row[col] = 1 if m.get('has_holy_spirit') else 0
                        elif col == 'age': new_row[col] = m.get('age', 0)
                        elif col == 'is_disabled': new_row[col] = m.get('is_disabled', 0)
                        elif col in m: new_row[col] = m[col]
                        else: new_row[col] = ''
                    cols_str = ", ".join(new_row.keys())
                    places = ", ".join(["?"] * len(new_row))
                    c.execute(f"INSERT INTO members ({cols_str}) VALUES ({places})", list(new_row.values()))
                    added += 1
            for p_code, dst_p in imported_photo_map.items():
                c.execute("UPDATE members SET image_path=? WHERE member_code=?", (dst_p, p_code))
            conn.commit(); conn.close()
            if os.path.exists(temp_dir): shutil.rmtree(temp_dir)
            self.load_known_faces()
            return True, f"Bulk sync complete: {added} added, {updated} updated."
        except Exception as e:
            if os.path.exists(temp_dir): shutil.rmtree(temp_dir)
            return False, f"Backend bulk import error: {str(e)}"

    def bulk_import_excel(self, excel_path, prefix="TJC"):
        try:
            df = pd.read_excel(excel_path)
            col_map = {
                "name": "name", "title": "title", "type": "type", "area": "area",
                "age category": "age_category", "dob": "dob", "date of baptism": "baptism_date",
                "phone": "phone", "email": "email", "address": "address",
                "holy spirit?": "has_holy_spirit", "remark": "remark"
            }
            df.columns = [str(c).strip().lower() for c in df.columns]
            added, skipped = 0, 0
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            for _, row in df.iterrows():
                data = {}
                for df_col, db_col in col_map.items():
                    if df_col in df.columns:
                        val = row[df_col]
                        if pd.isna(val): val = ""
                        if db_col == "has_holy_spirit":
                            str_val = str(val).strip().lower()
                            data[db_col] = 1 if str_val in ['1', 'yes', 'y', 'true', 't'] else 0
                        elif isinstance(val, (datetime, pd.Timestamp)):
                            data[db_col] = val.strftime('%d-%m-%Y')
                        else:
                            data[db_col] = str(val).strip()
                name = data.get("name", "")
                if not name: continue
                exists = cursor.execute("SELECT 1 FROM members WHERE name = ? COLLATE NOCASE",
                                        (name,)).fetchone()
                if exists: skipped += 1; continue
                for df_col in df.columns:
                    if df_col not in col_map and df_col not in ("member_code", "registration_date"):
                        val = row[df_col]
                        if pd.isna(val): val = ""
                        data[df_col.replace(' ', '_')] = str(val).strip()
                self.register_member(data, prefix=prefix)
                added += 1
            conn.close()
            return True, f"Excel Import Finished: {added} added, {skipped} skipped."
        except Exception as e:
            return False, f"Failed to parse Excel file: {str(e)}"

    def register_member(self, data, force_code=None, prefix=""):
        code = force_code if force_code else self.get_next_member_code(prefix=prefix)
        age = 0
        dob_str = data.get('dob', '')
        if dob_str:
            try:
                parts = dob_str.split('-')
                if len(parts) == 3:
                    birth = datetime.strptime(dob_str, '%d-%m-%Y') if len(parts[0]) == 2 \
                            else datetime.strptime(dob_str, '%Y-%m-%d')
                    age = (date.today() - birth.date()).days // 365
            except Exception: pass
        age_cat = data.get('age_category', '').strip()
        if dob_str and dob_str != "--":
            if age <= 12: age_cat = "Child"
            elif age <= 24: age_cat = "Youth"
            elif age <= 64: age_cat = "Adult"
            else: age_cat = "Elder"

        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        exists = c.execute("SELECT 1 FROM members WHERE member_code=?", (code,)).fetchone()
        if exists:
            conn.row_factory = sqlite3.Row
            old = conn.execute("SELECT * FROM members WHERE member_code=?", (code,)).fetchone()
            old = dict(old) if old else {}
            final_data = old.copy()
            for field in ('name','type','dob','baptism_date','address','email','phone',
                          'area','image_path','remark','age_category','title','reu_class'):
                if field in data:
                    if field in ('area','remark','title','reu_class'):
                        final_data[field] = data[field].strip()
                    else:
                        final_data[field] = data[field]
            if 'dob' in data: final_data['age'] = age
            if 'has_holy_spirit' in data:
                final_data['has_holy_spirit'] = 1 if data['has_holy_spirit'] else 0
            if 'dob' in data: final_data['age_category'] = age_cat
            c.execute("PRAGMA table_info(members)")
            db_cols = [row[1] for row in c.fetchall()]
            for k, v in data.items():
                if k in db_cols and k not in final_data and k != 'member_code' and k != 'registration_date':
                    final_data[k] = v
            sets = ", ".join([f"{k}=?" for k in final_data.keys()])
            vals = list(final_data.values()); vals.append(code)
            c.execute(f"UPDATE members SET {sets} WHERE member_code=?", vals)
        else:
            c.execute("PRAGMA table_info(members)")
            db_cols = [row[1] for row in c.fetchall()]
            final_data = {
                "member_code": code, "registration_date": str(date.today()),
                "name": data.get('name', ''), "type": data.get('type', 'Area Member'),
                "age": age, "dob": data.get('dob'), "baptism_date": data.get('baptism_date'),
                "address": data.get('address'), "email": data.get('email'), "phone": data.get('phone'),
                "has_holy_spirit": 1 if data.get('has_holy_spirit') else 0,
                "area": data.get('area', '').strip(), "image_path": data.get('image_path', ''),
                "remark": data.get('remark', '').strip(), "age_category": age_cat,
                "title": data.get('title', ''), "reu_class": data.get('reu_class', '')
            }
            for k, v in data.items():
                if k in db_cols and k not in final_data:
                    final_data[k] = v
            for col in db_cols:
                if col not in final_data: final_data[col] = None
            cols_str = ", ".join(final_data.keys())
            places = ", ".join(["?"] * len(final_data))
            c.execute(f"INSERT INTO members ({cols_str}) VALUES ({places})", list(final_data.values()))
        conn.commit(); conn.close()

        img_path = data.get('image_path', '')
        if img_path and os.path.exists(img_path):
            safe_name = "".join([ch for ch in data.get('name','') if ch.isalnum() or ch in (' ','_')]).strip()
            ext = os.path.splitext(img_path)[1] or ".jpg"
            new_path = os.path.join(self.face_dir, f"{code}_{safe_name}{ext}")
            if os.path.exists(self.face_dir):
                for fn in os.listdir(self.face_dir):
                    if fn.startswith(f"{code}_") and os.path.join(self.face_dir, fn) != new_path:
                        try: os.remove(os.path.join(self.face_dir, fn))
                        except Exception: pass
            try:
                shutil.copy2(img_path, new_path)
                self.schedule_face_cache_reload()
            except Exception as e:
                print(f"[WARN] Photo copy error: {e}")
        return code

    def delete_member(self, code):
        conn = sqlite3.connect(self.db_path)
        conn.execute("DELETE FROM members WHERE member_code=?", (code,))
        conn.commit(); conn.close()
        if os.path.exists(self.face_dir):
            for fn in os.listdir(self.face_dir):
                if fn.startswith(f"{code}_"):
                    try: os.remove(os.path.join(self.face_dir, fn))
                    except Exception as e: print(f"[WARN] Failed to delete face photo {fn}: {e}")
        self.schedule_face_cache_reload()
        return True

    def disable_member(self, code, remark=""):
        conn = sqlite3.connect(self.db_path)
        conn.execute("UPDATE members SET is_disabled = 1, disable_remark = ? WHERE member_code = ?",
                     (remark.strip(), code))
        conn.commit(); conn.close()
        self.schedule_face_cache_reload()
        return True

    def enable_member(self, code):
        conn = sqlite3.connect(self.db_path)
        conn.execute("UPDATE members SET is_disabled = 0 WHERE member_code = ?", (code,))
        conn.commit(); conn.close()
        self.schedule_face_cache_reload()
        return True

    # ── Sessions ──────────────────────────────────────────────────────────────
    def start_session(self, title, duration_mins=None, seminar_type='Other'):
        now = datetime.now()
        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute("INSERT INTO sessions (title,date,start_time,duration_mins,seminar_type) VALUES (?,?,?,?,?)",
                  (title, now.date(), now, duration_mins, seminar_type))
        self.active_session_id = c.lastrowid
        conn.commit(); conn.close()
        self.session_captured_ids = set()
        self.session_unknown_encodings = []
        self.pending_unknowns = {}
        self.frame_count = 0
        self.session_captured_names = set()
        print(f"[SESSION] Started '{title}' id={self.active_session_id}")
        return self.active_session_id

    def end_session(self):
        if self.active_session_id:
            conn = sqlite3.connect(self.db_path)
            conn.execute("UPDATE sessions SET end_time=? WHERE id=?",
                         (datetime.now(), self.active_session_id))
            conn.commit(); conn.close()
            print(f"[SESSION] Ended id={self.active_session_id}")
        self.active_session_id = None
        self.session_captured_ids = set()
        self.session_captured_names = set()
        self.session_unknown_encodings = []

    # ── Attendance marking ────────────────────────────────────────────────────
    def mark_attendance(self, name, member_code, frame, m_type='Area Member', bbox=None):
        if not self.active_session_id: return False, None
        if member_code and member_code in self.session_captured_ids: return False, None
        name_lower = name.strip().lower()
        if name_lower in self.session_captured_names: return False, None

        today = date.today()
        day_dir = os.path.join(self.records_dir, str(today))
        os.makedirs(day_dir, exist_ok=True)
        filename = f"S{self.active_session_id}_{member_code}_{datetime.now().strftime('%H%M%S')}.jpg"
        save_path = os.path.join(day_dir, filename)
        if frame is not None:
            to_save = frame.copy()
            if bbox:
                cv2.rectangle(to_save, (bbox[0], bbox[1]), (bbox[2], bbox[3]), COLOR_CYAN, 2)
                cv2.putText(to_save, name, (bbox[0], bbox[1] - 10),
                            cv2.FONT_HERSHEY_SIMPLEX, 0.8, COLOR_CYAN, 2)
            ok = cv2.imwrite(save_path, to_save)
            if not ok:
                print(f"[WARN] imwrite failed: {save_path}")
                save_path = os.path.join("records", filename)
                cv2.imwrite(save_path, frame)
        else:
            if m_type and os.path.exists(m_type) and m_type.endswith(('.jpg', '.png')):
                shutil.copy(m_type, save_path)
            else:
                save_path = ""
        conn = sqlite3.connect(self.db_path)
        conn.execute(
            "INSERT INTO attendance (person_name,member_code,session_id,record_image,"
            "check_in_time,service_date,status) VALUES (?,?,?,?,?,?,?)",
            (name, member_code, self.active_session_id, save_path,
             datetime.now(), today, m_type))
        conn.commit(); conn.close()
        self.session_captured_ids.add(member_code)
        self.session_captured_names.add(name.strip().lower())
        print(f"[ATT] Marked: {name} ({member_code}) -> {save_path}")
        return True, save_path

    def save_unknown(self, frame, bbox=None):
        if not self.active_session_id: return None
        today = date.today()
        day_dir = os.path.join(self.unknown_dir, str(today))
        os.makedirs(day_dir, exist_ok=True)
        ts = datetime.now().strftime('%H%M%S_%f')
        filename = f"S{self.active_session_id}_unk_{ts}.jpg"
        save_path = os.path.join(day_dir, filename)
        to_save = frame
        if bbox:
            try:
                x1, y1, x2, y2 = map(int, bbox)
                h, w = frame.shape[:2]
                cx, cy = (x1+x2)//2, (y1+y2)//2
                side = int(max(x2-x1, y2-y1) * 1.5)
                if side > 5:
                    nx1, ny1 = max(0, cx-side//2), max(0, cy-side//2)
                    nx2, ny2 = min(w, nx1+side), min(h, ny1+side)
                    if nx2 > nx1 and ny2 > ny1:
                        to_save = frame[ny1:ny2, nx1:nx2].copy()
            except Exception as e:
                print(f"[ERROR] Crop failed: {e}"); to_save = frame.copy()
        if bbox and to_save.shape[0] == frame.shape[0]:
            cv2.rectangle(to_save, (bbox[0], bbox[1]), (bbox[2], bbox[3]), COLOR_CYAN, 2)
            cv2.putText(to_save, "Unknown", (bbox[0], bbox[1] - 10),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.8, COLOR_CYAN, 2)
        ok = cv2.imwrite(save_path, to_save)
        if not ok:
            print(f"[WARN] imwrite failed: {save_path}"); return None
        conn = sqlite3.connect(self.db_path)
        conn.execute(
            "INSERT INTO attendance (person_name,member_code,session_id,record_image,"
            "check_in_time,service_date,status) VALUES (?,?,?,?,?,?,?)",
            ('Unknown', None, self.active_session_id, save_path,
             datetime.now(), today, 'unknown'))
        conn.commit(); conn.close()
        print(f"[UNK] Saved unknown: {save_path}")
        return save_path

    def identify_unknown(self, attendance_id, name, member_code, m_type):
        conn = sqlite3.connect(self.db_path)
        conn.execute("UPDATE attendance SET person_name=?,member_code=?,status=? WHERE id=?",
                     (name, member_code, m_type, attendance_id))
        conn.commit(); conn.close()
        if member_code: self.session_captured_ids.add(member_code)
        if name: self.session_captured_names.add(name.strip().lower())

    def is_quality_unknown_face(self, face, frame_w, frame_h, frame=None):
        if face is None: return False
        det_score = float(getattr(face, 'det_score', 0.0) or 0.0)
        if det_score < 0.72: return False
        bbox = face.bbox.astype(int)
        x1, y1, x2, y2 = map(int, bbox)
        fw, fh = x2 - x1, y2 - y1
        if fw < 60 or fh < 60: return False
        margin = 8
        if x1 <= margin or y1 <= margin or x2 >= (frame_w - margin) or y2 >= (frame_h - margin):
            return False
        pose = getattr(face, 'pose', None)
        if pose is not None:
            try:
                yaw, pitch = abs(float(pose[1])), abs(float(pose[0]))
                if yaw > 32 or pitch > 28: return False
            except Exception: pass
        if frame is not None:
            try:
                crop = frame[max(0, y1):min(frame.shape[0], y2), max(0, x1):min(frame.shape[1], x2)]
                if crop.size == 0: return False
                gray = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY) if len(crop.shape) == 3 else crop
                if cv2.Laplacian(gray, cv2.CV_64F).var() < 35.0: return False
            except Exception: return False
        return True

    def _match_face_vectorized(self, current_embedding, threshold=0.45):
        if current_embedding is None or not self.known_face_encodings:
            return None, "Unknown", 0.0
        anorm = np.linalg.norm(current_embedding)
        if anorm == 0: anorm = 1e-9
        current_norm = current_embedding / anorm
        if hasattr(self, 'known_matrix') and len(self.known_matrix) > 0:
            similarities = np.dot(self.known_matrix, current_norm)
            best_idx = int(np.argmax(similarities))
            highest_sim = float(similarities[best_idx])
            if highest_sim >= threshold:
                return (self.known_face_ids[best_idx], self.known_face_names[best_idx], highest_sim)
            return None, "Unknown", highest_sim
        else:
            known_matrix = np.array(self.known_face_encodings, dtype=np.float32)
            bnorm = np.linalg.norm(known_matrix, axis=1)
            dot_product = np.dot(known_matrix, current_embedding)
            similarities = dot_product / (anorm * bnorm + 1e-9)
            best_idx = int(np.argmax(similarities))
            highest_sim = float(similarities[best_idx])
            if highest_sim >= threshold:
                return (self.known_face_ids[best_idx], self.known_face_names[best_idx], highest_sim)
            return None, "Unknown", highest_sim

    def process_frame(self, frame):
        results = []
        if not self.is_prepared: return frame, results
        if self.flip_mode == 1: frame = cv2.flip(frame, 1)
        elif self.flip_mode == 2: frame = cv2.flip(frame, 0)
        elif self.flip_mode == 3: frame = cv2.rotate(frame, cv2.ROTATE_180)

        h, w = frame.shape[:2]
        if w != self.process_width:
            scale = self.process_width / w
            new_h = int(h * scale)
            small = cv2.resize(frame, (self.process_width, new_h))
        else:
            scale = 1.0; small = frame

        if self.frame_count % self.process_every_n_frames == 0:
            if self.bright_light_mode:
                small = self.apply_smart_bright_light_compensation(small)
            faces = self.face_app.get(small)
            for face in faces:
                embedding = face.embedding
                user_id, name, sim = self._match_face_vectorized(embedding, threshold=0.45)
                box = face.bbox.astype(int)
                x1, y1, x2, y2 = [int(coord / scale) for coord in box]
                bbox = [x1, y1, x2, y2]

                if user_id and name != "Unknown":
                    meta = getattr(self, 'known_member_meta', {}).get(user_id, {})
                    m_type = meta.get('type', 'area member')
                    m_title = meta.get('title', '')
                    if not hasattr(self, '_last_activity_ui_times'):
                        self._last_activity_ui_times = {}
                    now_time = time.time()
                    is_new = (user_id not in self._last_activity_ui_times or
                              (now_time - self._last_activity_ui_times[user_id] > 3.0))
                    if is_new:
                        self._last_activity_ui_times[user_id] = now_time
                    results.append({'name': name, 'code': user_id, 'bbox': bbox,
                                    'new': is_new, 'img': None, 'type': m_type, 'title': m_title})
                    if user_id not in self.session_captured_ids:
                        new_att, img = self.mark_attendance(name, user_id, frame, m_type, bbox=bbox)
                        results[-1]['img'] = img
                    to_del = []
                    for uid, p in self.pending_unknowns.items():
                        pb = p['bbox']
                        dist = ((bbox[0]+bbox[2])/2 - (pb[0]+pb[2])/2)**2 + \
                               ((bbox[1]+bbox[3])/2 - (pb[1]+pb[3])/2)**2
                        if dist < (max(bbox[2]-bbox[0], 50)**2): to_del.append(uid)
                    for uid in to_del: del self.pending_unknowns[uid]
                elif self.active_session_id:
                    if not self.is_quality_unknown_face(face, small.shape[1], small.shape[0], frame=small):
                        continue
                    if bbox[0] <= 10 or bbox[1] <= 10 or bbox[2] >= (w - 10) or bbox[3] >= (h - 10):
                        continue
                    if (bbox[2] - bbox[0]) < 45: continue

                    is_saved = False
                    if self.session_unknown_encodings:
                        unk_matrix = np.array(self.session_unknown_encodings, dtype=np.float32)
                        anorm = np.linalg.norm(embedding) or 1e-9
                        bnorm = np.linalg.norm(unk_matrix, axis=1); bnorm[bnorm == 0] = 1e-9
                        dots = np.dot(unk_matrix, embedding)
                        unk_sims = dots / (anorm * bnorm + 1e-9)
                        if np.max(unk_sims) > 0.65: is_saved = True
                    if is_saved:
                        results.append({'name': 'Unknown', 'code': '', 'bbox': bbox,
                                        'new': False, 'type': 'unknown'})
                        continue

                    target_uid = None
                    for uid, p in self.pending_unknowns.items():
                        sim = np.dot(embedding, p['enc']) / (
                            (np.linalg.norm(embedding) * np.linalg.norm(p['enc'])) + 1e-9)
                        if sim > 0.65: target_uid = uid; break

                    now = time.time()
                    if target_uid:
                        p = self.pending_unknowns[target_uid]
                        p['last_seen'] = now
                        p['hit_count'] = p.get('hit_count', 1) + 1
                        if face.det_score > p['best_score']:
                            p['best_score'] = face.det_score
                            p['best_frame'] = frame.copy()
                            p['bbox'] = bbox
                        if p['hit_count'] >= 3:
                            self.session_unknown_encodings.append(p['enc'])
                            captured_frame = p['best_frame']
                            captured_bbox = list(p['bbox'])
                            del self.pending_unknowns[target_uid]

                            def _bg_save(f=captured_frame, b=captured_bbox):
                                return self.save_unknown(f, bbox=b)

                            import concurrent.futures
                            if not hasattr(self, '_unk_executor'):
                                self._unk_executor = concurrent.futures.ThreadPoolExecutor(
                                    max_workers=1, thread_name_prefix='unk_save')
                            future = self._unk_executor.submit(_bg_save)
                            results.append({'name': 'Unknown', 'code': '', 'bbox': captured_bbox,
                                            'new': True, 'img': None, '_save_future': future,
                                            'type': 'unknown'})
                    else:
                        uid = str(uuid.uuid4())
                        self.pending_unknowns[uid] = {
                            'enc': embedding, 'first_seen': now, 'last_seen': now,
                            'best_score': face.det_score, 'best_frame': frame.copy(),
                            'bbox': bbox, 'hit_count': 1}

        for r in results:
            b = r['bbox']
            cv2.rectangle(frame, (b[0], b[1]), (b[2], b[3]), COLOR_CYAN, 2)
            cv2.putText(frame, r['name'], (b[0], b[1] - 10),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.7, COLOR_CYAN, 2)
        self.frame_count += 1
        return frame, results

    # ── Summary & waiting list ────────────────────────────────────────────────
    def get_summary(self, default_area=None):
        conn = sqlite3.connect(self.db_path, timeout=10)
        conn.execute("PRAGMA busy_timeout=10000")
        try:
            area_total = conn.execute(
                "SELECT COUNT(*) FROM members WHERE type='Area Member' "
                "AND (is_disabled=0 OR is_disabled IS NULL)").fetchone()[0]
            if self.active_session_id:
                sid = self.active_session_id
                counts = conn.execute("""
                    SELECT
                      SUM(CASE WHEN LOWER(COALESCE(a.status,m.type,''))='area member' THEN 1 ELSE 0 END),
                      SUM(CASE WHEN LOWER(COALESCE(a.status,m.type,''))='other area member' THEN 1 ELSE 0 END),
                      SUM(CASE WHEN LOWER(COALESCE(a.status,m.type,'')) LIKE '%truth%' THEN 1 ELSE 0 END),
                      SUM(CASE WHEN LOWER(COALESCE(a.status,m.type,''))='unknown' THEN 1 ELSE 0 END)
                    FROM attendance a LEFT JOIN members m ON a.member_code=m.member_code
                    WHERE a.session_id=?
                """, (sid,)).fetchone()
                p_area_member, p_other_member, p_truth, waiting = [int(v or 0) for v in counts]
                df = pd.read_sql("""
                    SELECT a.id, COALESCE(a.person_name,m.name) AS name,
                           COALESCE(m.age_category,'') AS age,
                           COALESCE(m.member_code,a.member_code) AS member_code,
                           COALESCE(a.status,m.type) AS type,
                           COALESCE(m.area,'') AS area,
                           a.record_image, a.check_in_time, a.status
                    FROM attendance a LEFT JOIN members m ON a.member_code=m.member_code
                    WHERE a.session_id=?
                    ORDER BY a.check_in_time DESC, a.id DESC LIMIT 20
                """, conn, params=[sid])
                present = p_area_member + p_other_member + p_truth
                area_rate = (p_area_member / area_total * 100) if area_total else 0.0
                overall_rate = (present / area_total * 100) if area_total else 0.0
            else:
                present = p_area_member = p_other_member = p_truth = waiting = 0
                area_rate = overall_rate = 0.0
                df = pd.DataFrame()
        finally:
            conn.close()
        return {"p_total": present, "p_area_member": p_area_member,
                "p_other_member": p_other_member, "p_truth": p_truth,
                "waiting": waiting, "area_rate": area_rate,
                "overall_rate": overall_rate, "list": df}

    def get_waiting_list(self, session_id=None):
        sid = session_id or self.active_session_id
        if not sid: return []
        conn = sqlite3.connect(self.db_path)
        rows = conn.execute("""
            SELECT id, record_image, check_in_time FROM attendance
            WHERE session_id=? AND status='unknown'
            ORDER BY check_in_time DESC, id DESC LIMIT 10
        """, (sid,)).fetchall()
        conn.close()
        return rows

    def get_periodical_stats(self, period_type='weekly', seminar_filter='All Sessions',
                             default_area=None, start_date=None, end_date=None, custom_date=None):
        conn = sqlite3.connect(self.db_path)
        area_member_db_count = conn.execute(
            "SELECT COUNT(*) FROM members WHERE type='Area Member' "
            "AND (is_disabled = 0 OR is_disabled IS NULL)").fetchone()[0]
        date_fmt = {'weekly': '%Y-W%W', 'monthly': '%Y-%m'}.get(period_type, '%Y')
        if seminar_filter == 'All Sessions': where_clause = ""
        elif seminar_filter == 'Fri & Sat':
            where_clause = "WHERE s.seminar_type IN ('Friday Seminar', 'Saturday Seminar')"
        else:
            where_clause = f"WHERE s.seminar_type = '{seminar_filter}'"
        if start_date and end_date:
            if where_clause: where_clause += f" AND s.date BETWEEN '{start_date}' AND '{end_date}'"
            else: where_clause = f"WHERE s.date BETWEEN '{start_date}' AND '{end_date}'"
        elif custom_date:
            if where_clause: where_clause += f" AND strftime('{date_fmt}', s.date) LIKE '{custom_date}%'"
            else: where_clause = f"WHERE strftime('{date_fmt}', s.date) LIKE '{custom_date}%'"
        query = f"""
            SELECT strftime('{date_fmt}', s.date) as period,
                COUNT(a.id) as present,
                SUM(CASE WHEN m.title = 'Brother' THEN 1 ELSE 0 END) as bro,
                SUM(CASE WHEN m.title = 'Sister' THEN 1 ELSE 0 END) as sis,
                SUM(CASE WHEN LOWER(COALESCE(a.status, m.type)) = 'area member' THEN 1 ELSE 0 END) as area_present,
                SUM(CASE WHEN LOWER(COALESCE(a.status, m.type)) = 'other area member' THEN 1 ELSE 0 END) as other_mbr,
                SUM(CASE WHEN LOWER(COALESCE(a.status, m.type)) LIKE '%truth%' THEN 1 ELSE 0 END) as ts,
                COUNT(DISTINCT s.id) as sess_count
            FROM sessions s
            JOIN attendance a ON a.session_id = s.id
            LEFT JOIN members m ON a.member_code = m.member_code
            {where_clause}
            GROUP BY period ORDER BY period DESC
        """
        df = pd.read_sql(query, conn)
        if not df.empty:
            def format_p(p):
                try:
                    if period_type == 'weekly':
                        y, w = p.split('-W'); return f"Week {w}, {y}"
                    elif period_type == 'monthly':
                        return datetime.strptime(p, '%Y-%m').strftime('%b %Y').upper()
                    return p
                except: return p
            df['period'] = df['period'].apply(format_p)
            df['overall_rate'] = (df['present'] / (area_member_db_count * df['sess_count'].replace(0, 1)) * 100).fillna(0)
            df['area_rate'] = (df['area_present'] / (area_member_db_count * df['sess_count'].replace(0, 1)) * 100).fillna(0)
        conn.close()
        return df

    def get_detailed_period_sessions(self, period_str, period_type='monthly',
                                     seminar_filter='All Sessions', default_area=None):
        conn = sqlite3.connect(self.db_path)
        area_member_db_count = conn.execute(
            "SELECT COUNT(*) FROM members WHERE type='Area Member' "
            "AND (is_disabled = 0 OR is_disabled IS NULL)").fetchone()[0]
        if period_type == 'weekly':
            try:
                import re
                match = re.search(r'Week (\d+), (\d+)', period_str)
                w, y = match.groups()
                sql_period = f"{y}-W{int(w):02d}"; date_fmt = '%Y-W%W'
            except: conn.close(); return pd.DataFrame()
        elif period_type == 'monthly':
            try:
                dt = datetime.strptime(period_str, '%b %Y')
                sql_period = dt.strftime('%Y-%m'); date_fmt = '%Y-%m'
            except: conn.close(); return pd.DataFrame()
        else:
            sql_period = period_str; date_fmt = '%Y'
        if seminar_filter == 'All Sessions':
            where_clause = f"WHERE strftime('{date_fmt}', s.date) = ?"
        elif seminar_filter == 'Fri & Sat':
            where_clause = f"WHERE s.seminar_type IN ('Friday Seminar', 'Saturday Seminar') AND strftime('{date_fmt}', s.date) = ?"
        else:
            s_filter = "Other" if seminar_filter == "Other Sessions" else seminar_filter
            where_clause = f"WHERE s.seminar_type = '{s_filter}' AND strftime('{date_fmt}', s.date) = ?"
        query = f"""
            SELECT s.date as Date, s.seminar_type as Type,
                COUNT(a.id) as Present,
                SUM(CASE WHEN m.title = 'Brother' THEN 1 ELSE 0 END) as Bro,
                SUM(CASE WHEN m.title = 'Sister' THEN 1 ELSE 0 END) as Sis,
                SUM(CASE WHEN LOWER(COALESCE(a.status, m.type)) = 'area member' THEN 1 ELSE 0 END) as Area_Present,
                SUM(CASE WHEN LOWER(COALESCE(a.status, m.type)) = 'other area member' THEN 1 ELSE 0 END) as Other_Mbr,
                SUM(CASE WHEN LOWER(COALESCE(a.status, m.type)) LIKE '%truth%' THEN 1 ELSE 0 END) as TS
            FROM sessions s
            JOIN attendance a ON a.session_id = s.id
            LEFT JOIN members m ON a.member_code = m.member_code
            {where_clause}
            GROUP BY s.id ORDER BY s.date ASC
        """
        df = pd.read_sql(query, conn, params=[sql_period])
        if not df.empty:
            df['Area_Rate%'] = (df['Area_Present'] / (area_member_db_count or 1) * 100).fillna(0).round(1)
            df['Overall_Rate%'] = (df['Present'] / (area_member_db_count or 1) * 100).fillna(0).round(1)
        conn.close()
        return df

    def run(self):
        print("按 'q' 退出，按 's' 保存当前画面")
        while True:
            ret, frame = self.camera.read()
            if not ret:
                print("摄像头读取失败"); break
            annotated, _ = self.process_frame(frame)
            cv2.imshow('Church Attendance', annotated)
            key = cv2.waitKey(1) & 0xFF
            if key == ord('q'): break
            elif key == ord('s'):
                cv2.imwrite(f"capture_{datetime.now().strftime('%Y%m%d_%H%M%S')}.jpg", frame)
                print("画面已保存")
        self.camera.release()
        cv2.destroyAllWindows()


if __name__ == "__main__":
    system = InsightFaceAttendance(process_width=640, flip_mode=0)
    system.prepare(det_size=(320, 320))
    if len(system.known_face_encodings) == 0:
        print("请将会众照片放入 registered_faces 文件夹后重新运行。")
    else:
        try: system.run()
        except KeyboardInterrupt: print("\n程序已退出")