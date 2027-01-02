import http.server
import socketserver
import socket
import sys
import json
import sqlite3
import os
import glob
import re
import urllib.parse
import urllib.request
import base64
import tempfile
import threading
import time
import gc
import gzip
from datetime import datetime, timedelta, timezone

def get_vet_time():
    """Retorna la fecha y hora oficial de Venezuela (UTC-4) para servidores en la nube como Render."""
    return datetime.now(timezone.utc) - timedelta(hours=4)

HORA_APERTURA_OPS = int(os.environ.get("HORA_APERTURA_OPS", "6"))   # 6:00 AM VET
HORA_CIERRE_OPS = int(os.environ.get("HORA_CIERRE_OPS", "18"))      # 6:00 PM VET

def is_operator_write_blocked(dt=None):
    """Bloquea guardados de operadores de 6:00 PM a 6:00 AM VET (solo visualización). Supervisor sigue 24/7."""
    h = (dt or get_vet_time()).hour
    return h >= HORA_CIERRE_OPS or h < HORA_APERTURA_OPS
from collections import defaultdict
import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

PORT = int(os.environ.get("PORT", 8000))
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DB_PATH = os.environ.get("SALA_DB", os.path.join(BASE_DIR, "sala_situacional.db"))
PADRON_DB_PATH = os.environ.get("PADRON_DB", os.path.join(BASE_DIR, "padron_postes.db"))
PUBLIC_DIR = os.path.join(BASE_DIR, "public")
DOWNLOADS_DIR = os.path.join(os.path.expanduser("~"), "Downloads")
WORKSPACE_DIR = os.path.join(os.path.expanduser("~"), "Desktop")
if not os.path.exists(WORKSPACE_DIR):
    WORKSPACE_DIR = BASE_DIR

_padron_lock = threading.Lock()

def get_db():
    conn = sqlite3.connect(DB_PATH, timeout=30.0)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute("PRAGMA journal_mode = WAL")
        conn.execute("PRAGMA synchronous = NORMAL")
        conn.execute("PRAGMA busy_timeout = 15000")
    except Exception:
        pass
    return conn

def get_padron_db():
    if not os.path.exists(PADRON_DB_PATH):
        with _padron_lock:
            if not os.path.exists(PADRON_DB_PATH):
                partes = sorted(glob.glob(PADRON_DB_PATH + ".part*"))
                if partes:
                    try:
                        with open(PADRON_DB_PATH, "wb") as f_out:
                            for p in partes:
                                with open(p, "rb") as f_in:
                                    f_out.write(f_in.read())
                        print(f"Padron de postes auto-reensamblado con exito desde {len(partes)} partes.")
                    except Exception as e:
                        print("Error reensamblando padron de postes:", e)
                        return None
                else:
                    return None
    try:
        conn = sqlite3.connect(f"file:{PADRON_DB_PATH}?mode=ro", uri=True, timeout=15.0)
        conn.row_factory = sqlite3.Row
        return conn
    except Exception:
        return None

GITHUB_TOKEN = os.environ.get("GITHUB_TOKEN", "").strip()
GITHUB_REPO = os.environ.get("GITHUB_REPO", "contrerasangelen/sala-situacional-zulia").strip()
BACKUP_BRANCH = os.environ.get("BACKUP_BRANCH", "backup-db").strip()

_backup_lock = threading.Lock()       # Solo protege variables de estado (instantáneo)
_backup_run_lock = threading.Lock()   # Evita dos respaldos simultáneos (no bloquea guardados)
_export_lock = threading.Lock()       # Evita dos exportaciones Excel pesadas simultáneas (protege RAM)
_db_dirty = False
_last_write_ts = 0.0
_last_backup_ts = 0.0
_last_backup_at = None
_last_backup_error = None

def mark_db_dirty():
    global _db_dirty, _last_write_ts
    with _backup_lock:
        _db_dirty = True
        _last_write_ts = time.time()

def _gh_api(method, endpoint, payload=None):
    url = f"https://api.github.com{endpoint}"
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    headers = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
        "User-Agent": "SalaSituacionalBackup/1.0",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    if data is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    with urllib.request.urlopen(req, timeout=60) as resp:
        return json.loads(resp.read().decode("utf-8"))

def _local_db_signature():
    if not os.path.exists(DB_PATH):
        return (0, "")
    conn = sqlite3.connect(DB_PATH)
    try:
        gest = conn.execute("SELECT COUNT(*) FROM casos WHERE estado_auditoria='GESTIONADO'").fetchone()[0]
        max_act = conn.execute("SELECT COALESCE(MAX(actualizado_en), '') FROM casos WHERE actualizado_en LIKE '20%'").fetchone()[0] or ""
        return (gest, str(max_act))
    except Exception:
        return (0, "")
    finally:
        conn.close()

def restore_db_from_github_if_newer():
    global _last_backup_at, _last_backup_error
    if not GITHUB_TOKEN:
        return
    try:
        ref = _gh_api("GET", f"/repos/{GITHUB_REPO}/git/ref/heads/{BACKUP_BRANCH}")
        commit_sha = ref["object"]["sha"]
        commit = _gh_api("GET", f"/repos/{GITHUB_REPO}/git/commits/{commit_sha}")
        tree = _gh_api("GET", f"/repos/{GITHUB_REPO}/git/trees/{commit['tree']['sha']}")
        entries = {e["path"]: e["sha"] for e in tree.get("tree", [])}
        db_entry_name = "sala_situacional.db.gz" if "sala_situacional.db.gz" in entries else ("sala_situacional.db" if "sala_situacional.db" in entries else None)
        if not db_entry_name or "backup_meta.json" not in entries:
            return
        meta_blob = _gh_api("GET", f"/repos/{GITHUB_REPO}/git/blobs/{entries['backup_meta.json']}")
        meta = json.loads(base64.b64decode(meta_blob["content"]).decode("utf-8"))
        remote_max = str(meta.get("max_actualizado", ""))
        remote_gest = int(meta.get("gestionados", 0))
        local_gest, local_max = _local_db_signature()

        if remote_max.startswith("20") and (remote_max > local_max or (remote_max == local_max and remote_gest > local_gest)):
            db_blob = _gh_api("GET", f"/repos/{GITHUB_REPO}/git/blobs/{entries[db_entry_name]}")
            raw_bytes = base64.b64decode(db_blob["content"])
            del db_blob
            if db_entry_name.endswith(".gz"):
                raw_bytes = gzip.decompress(raw_bytes)
            tmp_path = DB_PATH + ".restore_tmp"
            with open(tmp_path, "wb") as f:
                f.write(raw_bytes)
            del raw_bytes
            for suffix in ("-wal", "-shm"):
                p_extra = DB_PATH + suffix
                if os.path.exists(p_extra):
                    try:
                        os.remove(p_extra)
                    except Exception:
                        pass
            os.replace(tmp_path, DB_PATH)
            _last_backup_at = meta.get("updated_at")
            gc.collect()
            print(f"[BACKUP] Restaurada BD desde {BACKUP_BRANCH}/{db_entry_name} ({_last_backup_at}, {remote_gest} gestionados)")
    except urllib.error.HTTPError as e:
        if e.code != 404:
            _last_backup_error = f"Restore HTTP {e.code}"
            print("[BACKUP] Error restaurando:", _last_backup_error)
    except Exception as e:
        _last_backup_error = str(e)
        print("[BACKUP] Error restaurando:", e)

def backup_db_to_github(reason="auto"):
    global _db_dirty, _last_backup_ts, _last_backup_at, _last_backup_error
    if not GITHUB_TOKEN:
        return {"ok": False, "error": "GITHUB_TOKEN no configurado"}
    # Lock propio del respaldo: NO bloquea los guardados de los operadores mientras se sube a GitHub
    if not _backup_run_lock.acquire(blocking=False):
        return {"ok": False, "error": "Respaldo ya en curso"}
    with _backup_lock:
        _db_dirty = False  # Se marca limpio al tomar la foto; nuevas llamadas lo vuelven a marcar
    try:
        try:
            fd, tmp_db = tempfile.mkstemp(suffix=".db")
            os.close(fd)
            fd_gz, tmp_gz = tempfile.mkstemp(suffix=".db.gz")
            os.close(fd_gz)
            try:
                src = sqlite3.connect(DB_PATH, timeout=30.0)
                dst = sqlite3.connect(tmp_db)
                src.backup(dst)
                dst.close()
                src.close()

                with open(tmp_db, "rb") as f_in, gzip.open(tmp_gz, "wb", compresslevel=1) as f_out:
                    while True:
                        chunk = f_in.read(65536)
                        if not chunk:
                            break
                        f_out.write(chunk)
                os.remove(tmp_db)
                tmp_db = None

                gz_size = os.path.getsize(tmp_gz)
                with open(tmp_gz, "rb") as f:
                    db_b64 = base64.b64encode(f.read()).decode("ascii")
                os.remove(tmp_gz)
                tmp_gz = None
            finally:
                for p_tmp in (tmp_db, tmp_gz):
                    if p_tmp and os.path.exists(p_tmp):
                        try:
                            os.remove(p_tmp)
                        except Exception:
                            pass

            gest, max_act = _local_db_signature()
            now_str = get_vet_time().strftime("%Y-%m-%d %H:%M:%S")
            meta_bytes = json.dumps({
                "updated_at": now_str,
                "gestionados": gest,
                "max_actualizado": max_act,
                "reason": reason,
                "compressed": True,
                "db_file": "sala_situacional.db.gz",
                "size_gz_bytes": gz_size
            }).encode("utf-8")
            meta_b64 = base64.b64encode(meta_bytes).decode("ascii")

            try:
                ref = _gh_api("GET", f"/repos/{GITHUB_REPO}/git/ref/heads/{BACKUP_BRANCH}")
                parent_sha = ref["object"]["sha"]
            except urllib.error.HTTPError as e:
                if e.code == 404:
                    main_ref = _gh_api("GET", f"/repos/{GITHUB_REPO}/git/ref/heads/main")
                    parent_sha = main_ref["object"]["sha"]
                    _gh_api("POST", f"/repos/{GITHUB_REPO}/git/refs", {
                        "ref": f"refs/heads/{BACKUP_BRANCH}",
                        "sha": parent_sha
                    })
                else:
                    raise

            parent_commit = _gh_api("GET", f"/repos/{GITHUB_REPO}/git/commits/{parent_sha}")
            db_blob = _gh_api("POST", f"/repos/{GITHUB_REPO}/git/blobs", {"content": db_b64, "encoding": "base64"})
            del db_b64
            meta_blob = _gh_api("POST", f"/repos/{GITHUB_REPO}/git/blobs", {"content": meta_b64, "encoding": "base64"})
            del meta_b64

            tree = _gh_api("POST", f"/repos/{GITHUB_REPO}/git/trees", {
                "base_tree": parent_commit["tree"]["sha"],
                "tree": [
                    {"path": "sala_situacional.db.gz", "mode": "100644", "type": "blob", "sha": db_blob["sha"]},
                    {"path": "backup_meta.json", "mode": "100644", "type": "blob", "sha": meta_blob["sha"]},
                ]
            })
            commit = _gh_api("POST", f"/repos/{GITHUB_REPO}/git/commits", {
                "message": f"Auto-backup BD ({reason}) {now_str} VET",
                "tree": tree["sha"],
                "parents": [parent_sha]
            })
            _gh_api("PATCH", f"/repos/{GITHUB_REPO}/git/refs/heads/{BACKUP_BRANCH}", {"sha": commit["sha"], "force": True})

            with _backup_lock:
                _last_backup_ts = time.time()
                _last_backup_at = now_str
                _last_backup_error = None
            print(f"[BACKUP] Guardado en {BACKUP_BRANCH} ({reason}) a las {now_str}")
            return {"ok": True, "updated_at": now_str, "reason": reason}
        except Exception as e:
            with _backup_lock:
                _db_dirty = True
                _last_backup_error = str(e)
            print("[BACKUP] Error guardando:", e)
            return {"ok": False, "error": str(e)}
    finally:
        _backup_run_lock.release()
        gc.collect()

def _backup_worker():
    while True:
        time.sleep(30)
        if not GITHUB_TOKEN:
            continue
        with _backup_lock:
            dirty = _db_dirty
            since_write = time.time() - _last_write_ts
            since_backup = time.time() - _last_backup_ts
        if dirty:
            if since_write >= 180:
                backup_db_to_github(reason="idle")
            elif since_backup >= 300:
                backup_db_to_github(reason="periodic")

restore_db_from_github_if_newer()

def init_db_schema():
    conn = get_db()
    cur = conn.cursor()
    try:
        cols = [r[1] for r in cur.execute("PRAGMA table_info(casos)").fetchall()]
        if "consecutivo_linea" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN consecutivo_linea INTEGER DEFAULT 0")
        if "consecutivo_aprobado" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN consecutivo_aprobado INTEGER DEFAULT 0")
        if "consecutivo_aprobado_fecha" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN consecutivo_aprobado_fecha TEXT")
        if "consecutivo_impreso" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN consecutivo_impreso INTEGER DEFAULT 0")
        if "consecutivo_fecha_impresion" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN consecutivo_fecha_impresion TEXT")
        if "desestimado_aprobado" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN desestimado_aprobado INTEGER DEFAULT 0")
        if "inconsistencia_aprobada" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN inconsistencia_aprobada INTEGER DEFAULT 0")

        if "operador_nombre" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN operador_nombre TEXT")
        if "numero_medidor" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN numero_medidor TEXT")
        if "desestimado_verificado" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN desestimado_verificado INTEGER DEFAULT 0")
        if "desestimado_improcedente_flag" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN desestimado_improcedente_flag INTEGER DEFAULT 0")
        if "desestimado_operador_origen" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN desestimado_operador_origen INTEGER DEFAULT NULL")
        if "operador_validador_id" not in cols:
            cur.execute("ALTER TABLE casos ADD COLUMN operador_validador_id INTEGER DEFAULT NULL")

        # Column 'grupo' in operadores
        op_cols = [r[1] for r in cur.execute("PRAGMA table_info(operadores)").fetchall()]
        if "grupo" not in op_cols:
            cur.execute("ALTER TABLE operadores ADD COLUMN grupo TEXT DEFAULT 'PRINCIPAL'")
        cur.execute("UPDATE operadores SET grupo = 'PRINCIPAL' WHERE id <= 15")
        cur.execute("UPDATE operadores SET grupo = 'HISTORICO' WHERE id = 99")
        for i in range(16, 26):
            num_str = f"{i-15:02d}"
            cur.execute("""
                INSERT INTO operadores (id, nombre, pestaña, pin, activo, grupo)
                VALUES (?, ?, ?, '1234', 1, 'APOYO')
                ON CONFLICT(id) DO UPDATE SET grupo = 'APOYO'
            """, (i, f"APOYO {num_str}", f"AP{num_str} - APOYO {i-15}"))

        # Índices de aceleración extrema para evitar bloqueos con múltiples operadores
        cur.execute("PRAGMA journal_mode = WAL")
        cur.execute("PRAGMA synchronous = NORMAL")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_casos_op_estado ON casos(operador_id, estado_auditoria)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_casos_consecutivo ON casos(consecutivo_linea, consecutivo_impreso)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_casos_cons_aprob ON casos(consecutivo_linea, consecutivo_aprobado, consecutivo_impreso)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_casos_devuelto ON casos(devuelto_flag, estado_auditoria)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_casos_desestimado ON casos(desestimado_verificado, desestimado_aprobado)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_casos_actualizado ON casos(actualizado_en)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_casos_fecha_cont ON casos(fecha_contacto)")
        conn.commit()
    except Exception as e:
        print("Schema init notice:", e)
    finally:
        conn.close()

init_db_schema()
threading.Thread(target=_backup_worker, daemon=True).start()


# Formateo nacional de teléfonos
def format_phone(val):
    if not val:
        return ""
    s = ''.join(c for c in str(val) if c.isdigit())
    if not s:
        return ""
    if s.startswith('58') and len(s) == 12:
        s = s[2:]
    elif s.startswith('58') and len(s) in [2, 3]:
        return ""
    if len(s) == 10:
        return f"0{s[0:3]}-{s[3:6]}-{s[6:8]}-{s[8:10]}"
    if len(s) == 11 and s.startswith('0'):
        return f"{s[0:4]}-{s[4:7]}-{s[7:9]}-{s[9:11]}"
    if len(s) == 7:
        return f"0261-{s[0:3]}-{s[3:5]}-{s[5:7]}"
    return str(val).strip()

# Motor de Auditoría y Control de Calidad
def audit_case_coherence(cat_hom, estatus, persiste, requiere_campo, obs):
    obs_clean = (obs or "").lower().strip()
    cat_clean = (cat_hom or "").upper().strip()
    est_clean = (estatus or "").upper().strip()
    per_clean = (persiste or "").upper().strip()
    req_clean = (requiere_campo or "").upper().strip()
    
    warnings = []
    
    # 1. Caso de TX pero menciona poste / pica y poda sin recategorizar
    if "TX" in cat_clean or "TRANSFORMADOR" in cat_clean:
        if any(w in obs_clean for w in ["poste corroido", "poste quebrado", "poste caido", "poste oxidado", "cambio de poste", "poste chocado"]):
            if est_clean != "RECATEGORIZAR":
                warnings.append("El caso original es de Transformador (TX) pero la novedad reportada es daño físico en Poste. Debe marcarse estatus RECATEGORIZAR.")
        elif any(w in obs_clean for w in ["pica y poda", "arbol sobre cable", "ramas sobre linea"]):
            if est_clean != "RECATEGORIZAR":
                warnings.append("El caso original es de Transformador (TX) pero la novedad es Pica y Poda. Debe marcarse estatus RECATEGORIZAR.")
                
    # 2. Marcado como ATENDIDO pero dice que sigue la avería
    if est_clean == "ATENDIDO":
        if any(w in obs_clean for w in ["sin luz", "sin electricidad", "no han venido", "sigue la falla", "exploto", "sin servicio", "aun persiste"]):
            warnings.append("Incongruencia: Marcado como ATENDIDO, pero la observación dice que la avería aún persiste o siguen sin servicio.")
        if per_clean in ["POR INSPECCIONAR", "INSPECCIONADO", "POR MATERIAL"]:
            warnings.append("Incongruencia: Marcado como ATENDIDO, pero se indicó que el caso persiste o está pendiente de inspección.")
            
    # 3. Marcado como SIN COMUNICACION pero hay relato del usuario
    if est_clean in ["SIN COMUNICACIÓN", "SIN COMUNICACION"]:
        if len(obs_clean) > 25 and any(w in obs_clean for w in ["dice", "indica", "informo", "manifiesta", "hablo", "atendio el vecino", "senor"]):
            warnings.append("Incongruencia: Marcado como SIN COMUNICACIÓN, pero la observación contiene testimonios o declaraciones del usuario.")
            
    # 4. Falla NO persiste pero solicita campo
    if per_clean in ["NO", "RESUELTO", "ATENDIDO"] and req_clean == "SI":
        warnings.append("Incongruencia: Se indicó que la avería no persiste, pero se marcó que REQUIERE CAMPO (Cuadrilla).")
        
    return warnings

class SituationalRoomHandler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=PUBLIC_DIR, **kwargs)

    def do_GET(self):
        url = urllib.parse.urlparse(self.path)
        path = url.path
        query = urllib.parse.parse_qs(url.query)

        if path.startswith("/api/"):
            self.handle_api_get(path, query)
        else:
            filename_map = {
                "/": "monitor.html",
                "/monitor": "monitor.html",
                "/monitor.html": "monitor.html",
                "/operador": "operador.html",
                "/operador.html": "operador.html",
                "/supervisor": "supervisor.html",
                "/supervisor.html": "supervisor.html",
                "/accesos": "accesos.html",
                "/accesos.html": "accesos.html",
            }
            if path in filename_map:
                fname = filename_map[path]
                target_file = os.path.join(BASE_DIR, fname)
                if not os.path.exists(target_file):
                    target_file = os.path.join(PUBLIC_DIR, fname)
                if os.path.exists(target_file):
                    with open(target_file, "rb") as f:
                        data = f.read()
                    self.send_response(200)
                    self.send_header('Content-Type', 'text/html; charset=utf-8')
                    self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
                    self.send_header('Pragma', 'no-cache')
                    self.send_header('Expires', '0')
                    self.send_header('Content-Length', str(len(data)))
                    self.end_headers()
                    self.wfile.write(data)
                    return
            super().do_GET()

    def do_POST(self):
        url = urllib.parse.urlparse(self.path)
        path = url.path
        content_len = int(self.headers.get('Content-Length', 0))
        post_body = self.rfile.read(content_len) if content_len > 0 else b'{}'
        
        try:
            data = json.loads(post_body.decode('utf-8'))
        except Exception:
            data = {}

        if path.startswith("/api/"):
            self.handle_api_post(path, data)
        else:
            self.send_error(404, "Ruta no encontrada")

    def send_json(self, data, status=200):
        res = json.dumps(data, ensure_ascii=False)
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
        self.send_header('Pragma', 'no-cache')
        self.send_header('Expires', '0')
        self.end_headers()
        self.wfile.write(res.encode('utf-8'))

    def handle_api_get(self, path, query):
        conn = get_db()
        cur = conn.cursor()

        # Filtro de rango de fechas
        periodo = query.get("periodo", ["historico"])[0]
        f_desde = query.get("desde", [""])[0]
        f_hasta = query.get("hasta", [""])[0]

        now = get_vet_time()
        date_filter_sql = ""
        date_params = []

        if periodo == "diario":
            today_str = now.strftime("%Y-%m-%d")
            date_filter_sql = " AND (fecha_contacto = ? OR actualizado_en LIKE ?)"
            date_params = [today_str, f"{today_str}%"]
        elif periodo == "semanal":
            start_week = (now - timedelta(days=7)).strftime("%Y-%m-%d")
            date_filter_sql = " AND (fecha_contacto >= ? OR actualizado_en >= ?)"
            date_params = [start_week, start_week]
        elif periodo == "mensual":
            start_month = (now - timedelta(days=30)).strftime("%Y-%m-%d")
            date_filter_sql = " AND (fecha_contacto >= ? OR actualizado_en >= ?)"
            date_params = [start_month, start_month]
        elif f_desde and f_hasta:
            date_filter_sql = " AND ((fecha_contacto BETWEEN ? AND ?) OR (actualizado_en BETWEEN ? AND ?))"
            date_params = [f_desde, f_hasta, f_desde + " 00:00:00", f_hasta + " 23:59:59"]

        # 1. Estadísticas Globales
        if path == "/api/stats":
            scope_sql = " AND operador_id != 99" if periodo == "diario" else ""
            if periodo == "diario":
                cur.execute("""
                    SELECT COUNT(*) FROM casos
                    WHERE operador_id != 99
                      AND (estado_auditoria = 'PENDIENTE' OR (estado_auditoria = 'GESTIONADO' AND DATE(actualizado_en) = DATE('now', '-4 hours')))
                """)
                tot_casos = cur.fetchone()[0]
                cur.execute("""
                    SELECT COUNT(DISTINCT id_llamada) FROM casos
                    WHERE operador_id != 99
                      AND (estado_auditoria = 'PENDIENTE' OR (estado_auditoria = 'GESTIONADO' AND DATE(actualizado_en) = DATE('now', '-4 hours')))
                """)
                tot_clientes = cur.fetchone()[0]
            else:
                cur.execute("SELECT COUNT(*) FROM casos")
                tot_casos = cur.fetchone()[0]
                cur.execute("SELECT COUNT(DISTINCT id_llamada) FROM clientes")
                tot_clientes = cur.fetchone()[0]

            cur.execute(f"SELECT COUNT(*) FROM casos WHERE estatus_llamada IS NOT NULL AND estatus_llamada != ''{scope_sql}{date_filter_sql}", date_params)
            casos_auditados = cur.fetchone()[0]

            cur.execute(f"SELECT COUNT(DISTINCT id_llamada) FROM casos WHERE estatus_llamada IS NOT NULL AND estatus_llamada != ''{scope_sql}{date_filter_sql}", date_params)
            clientes_contactados = cur.fetchone()[0]

            cur.execute(f"SELECT COUNT(*) FROM casos WHERE estatus_llamada IN ('ATENDIDO', 'ATENDIDO POR TERCEROS'){scope_sql}{date_filter_sql}", date_params)
            casos_atendidos = cur.fetchone()[0]

            cur.execute(f"SELECT COUNT(*) FROM casos WHERE estatus_llamada IN ('SIN COMUNICACIÓN', 'SIN INFORMACION'){scope_sql}{date_filter_sql}", date_params)
            casos_sin_com = cur.fetchone()[0]

            cur.execute(f"SELECT COUNT(*) FROM casos WHERE estatus_llamada = 'POR ATENDER'{scope_sql}{date_filter_sql}", date_params)
            casos_por_atender = cur.fetchone()[0]

            cur.execute(f"SELECT COUNT(*) FROM casos WHERE requiere_campo = 'SI'{scope_sql}{date_filter_sql}", date_params)
            casos_requieren_campo = cur.fetchone()[0]

            cur.execute(f"SELECT COUNT(*) FROM casos WHERE inconsistencia_flag = 1{scope_sql}{date_filter_sql}", date_params)
            casos_inconsistentes = cur.fetchone()[0]

            cur.execute(f"SELECT COUNT(*) FROM casos WHERE devuelto_flag = 1{scope_sql}{date_filter_sql}", date_params)
            casos_devueltos = cur.fetchone()[0]

            cur.execute(f"SELECT COUNT(*) FROM casos WHERE (estatus_llamada = 'DESESTIMAR' OR persiste = 'DESESTIMAR'){scope_sql}{date_filter_sql}", date_params)
            casos_desestimados = cur.fetchone()[0]

            pct_avance = round(casos_auditados / tot_casos * 100, 1) if tot_casos else 0
            pct_efectividad = round(casos_atendidos / casos_auditados * 100, 1) if casos_auditados else 0

            conn.close()
            self.send_json({
                "periodo_activo": periodo,
                "tot_casos": tot_casos,
                "tot_clientes": tot_clientes,
                "casos_auditados": casos_auditados,
                "casos_pendientes": tot_casos - casos_auditados,
                "clientes_contactados": clientes_contactados,
                "casos_atendidos": casos_atendidos,
                "casos_sin_com": casos_sin_com,
                "casos_por_atender": casos_por_atender,
                "casos_requieren_campo": casos_requieren_campo,
                "casos_inconsistentes": casos_inconsistentes,
                "casos_devueltos": casos_devueltos,
                "casos_desestimados": casos_desestimados,
                "pct_avance": pct_avance,
                "pct_efectividad": pct_efectividad
            })

        # 2. Resumen de Operadores por Período
        elif path == "/api/operator_ping":
            op_id = query.get("operator_id", [None])[0]
            if op_id:
                now_vet = get_vet_time().strftime("%Y-%m-%d %H:%M:%S")
                cur.execute("UPDATE operadores SET ultima_actividad = ? WHERE id = ?", (now_vet, op_id))
                conn.commit()
            conn.close()
            self.send_json({"ok": True})
            return

        elif path == "/api/backup_status":
            conn.close()
            with _backup_lock:
                self.send_json({
                    "enabled": bool(GITHUB_TOKEN),
                    "branch": BACKUP_BRANCH,
                    "last_backup_at": _last_backup_at,
                    "last_error": _last_backup_error,
                    "dirty": _db_dirty,
                    "operadores_habilitados": not is_operator_write_blocked(),
                    "horario_operadores": f"{HORA_APERTURA_OPS:02d}:00 - {HORA_CIERRE_OPS:02d}:00 VET"
                })
            return

        elif path == "/api/operators_stats":
            sub_date = ""
            if date_filter_sql:
                sub_date = date_filter_sql.replace("fecha_contacto", "c.fecha_contacto").replace("actualizado_en", "c.actualizado_en")

            grupo_param = (query.get("grupo", [None])[0] or "").lower()
            where_ops = "WHERE o.id != 99"
            if grupo_param == "principal":
                where_ops += " AND o.id <= 15"
            elif grupo_param == "apoyo":
                where_ops += " AND o.id > 15 AND o.id != 99"

            cur.execute(f"""
            SELECT 
                o.id, o.nombre, o.pestaña, o.ultima_actividad, o.activo,
                COALESCE(o.grupo, CASE WHEN o.id <= 15 THEN 'PRINCIPAL' ELSE 'APOYO' END) as grupo,
                COUNT(CASE WHEN c.estado_auditoria = 'PENDIENTE' OR (c.estado_auditoria = 'GESTIONADO' AND DATE(c.actualizado_en) = DATE('now', '-4 hours')) THEN 1 END) as tot_casos,
                COUNT(DISTINCT CASE WHEN c.estado_auditoria = 'PENDIENTE' OR (c.estado_auditoria = 'GESTIONADO' AND DATE(c.actualizado_en) = DATE('now', '-4 hours')) THEN c.id_llamada END) as tot_clientes,
                SUM(CASE WHEN c.estatus_llamada IS NOT NULL AND c.estatus_llamada != '' {sub_date} THEN 1 ELSE 0 END) as auditados,
                SUM(CASE WHEN c.estatus_llamada IN ('ATENDIDO', 'ATENDIDO POR TERCEROS', 'ATENDIDO / CONSECUTIVO LINEA') {sub_date} THEN 1 ELSE 0 END) as atendidos,
                SUM(CASE WHEN c.estatus_llamada IN ('SIN COMUNICACIÓN', 'SIN COMUNICACION', 'SIN INFORMACIÓN', 'SIN INFORMACION') {sub_date} THEN 1 ELSE 0 END) as sin_com,
                SUM(CASE WHEN c.estatus_llamada = 'POR ATENDER' {sub_date} THEN 1 ELSE 0 END) as por_atender,
                SUM(CASE WHEN c.estatus_llamada = 'DESESTIMAR' {sub_date} THEN 1 ELSE 0 END) as desestimar,
                SUM(CASE WHEN c.estatus_llamada IN ('RECATEGORIZAR', 'RECATEGORIZADO (APROBADO)') {sub_date} THEN 1 ELSE 0 END) as recategorizar,
                SUM(CASE WHEN c.estatus_llamada IS NOT NULL AND c.estatus_llamada != '' AND c.estatus_llamada NOT IN ('ATENDIDO', 'ATENDIDO POR TERCEROS', 'ATENDIDO / CONSECUTIVO LINEA', 'SIN COMUNICACIÓN', 'SIN COMUNICACION', 'SIN INFORMACIÓN', 'SIN INFORMACION', 'POR ATENDER', 'DESESTIMAR', 'RECATEGORIZAR', 'RECATEGORIZADO (APROBADO)') {sub_date} THEN 1 ELSE 0 END) as otros_estatus,
                SUM(CASE WHEN c.requiere_campo = 'SI' {sub_date} THEN 1 ELSE 0 END) as campo,
                SUM(CASE WHEN c.inconsistencia_flag = 1 {sub_date} THEN 1 ELSE 0 END) as inconsistencias,
                SUM(CASE WHEN c.devuelto_flag = 1 THEN 1 ELSE 0 END) as devueltos
            FROM operadores o
            LEFT JOIN casos c ON o.id = c.operador_id
            {where_ops}
            GROUP BY o.id
            ORDER BY o.id
            """, date_params * 9 if sub_date else ())
            
            rows = [dict(r) for r in cur.fetchall()]
            
            for r in rows:
                t_c = r["tot_casos"] or 0
                aud = r["auditados"] or 0
                r["pendientes"] = max(0, t_c - aud)
                r["pct_avance"] = round(aud / t_c * 100, 1) if t_c else 0
                r["pct_efectividad"] = round((r["atendidos"] or 0) / aud * 100, 1) if aud else 0
                
                is_active = False
                if r["ultima_actividad"]:
                    try:
                        last_t = datetime.strptime(r["ultima_actividad"], "%Y-%m-%d %H:%M:%S")
                        if abs((now.replace(tzinfo=None) - last_t).total_seconds()) < 300:
                            is_active = True
                    except Exception:
                        pass
                r["is_active"] = is_active
                
            conn.close()
            self.send_json(rows)

        # 3. Lista de Archivos Disponibles para Cruce (Downloads y Directorio)
        elif path == "/api/supervisor/available_files":
            found_files = []
            
            # Buscar en Downloads
            if os.path.exists(DOWNLOADS_DIR):
                for f in glob.glob(os.path.join(DOWNLOADS_DIR, "*.xlsx")):
                    found_files.append({"nombre": os.path.basename(f), "ruta": f, "carpeta": "Descargas"})

            # Buscar en Workspace
            if os.path.exists(WORKSPACE_DIR):
                for f in glob.glob(os.path.join(WORKSPACE_DIR, "*.xlsx")):
                    if "SISTEMA" not in f.upper():
                        found_files.append({"nombre": os.path.basename(f), "ruta": f, "carpeta": "Directorio Proyecto"})

            conn.close()
            self.send_json(found_files)

        # 4. Parroquias Críticas
        elif path == "/api/parish_stats":
            cur.execute("""
            SELECT 
                parroquia, municipio,
                COUNT(*) as total,
                SUM(CASE WHEN estatus_llamada IN ('ATENDIDO', 'ATENDIDO POR TERCEROS') THEN 1 ELSE 0 END) as atendidos,
                SUM(CASE WHEN estatus_llamada = 'SIN COMUNICACIÓN' THEN 1 ELSE 0 END) as sin_com,
                SUM(CASE WHEN categoria_homologada LIKE '%TX%' OR categoria_homologada LIKE '%TRANSFORMADOR%' THEN 1 ELSE 0 END) as casos_tx
            FROM casos
            WHERE parroquia IS NOT NULL AND parroquia != ''
            GROUP BY parroquia, municipio
            ORDER BY total DESC
            LIMIT 10
            """)
            rows = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(rows)

        # 5. Ticker de logs recientes
        elif path == "/api/recent_logs":
            cur.execute("""
            SELECT l.timestamp, l.detalle, o.nombre as operador_nombre
            FROM logs l
            LEFT JOIN operadores o ON l.operador_id = o.id
            ORDER BY l.id DESC
            LIMIT 8
            """)
            rows = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(rows)

        # 6. Lista de operadores
        elif path == "/api/operators_list":
            grupo_param = (query.get("grupo", [None])[0] or "").lower()
            where_ops = "WHERE id != 99"
            if grupo_param == "principal":
                where_ops += " AND id <= 15"
            elif grupo_param == "apoyo":
                where_ops += " AND id > 15 AND id != 99"
            cur.execute(f"SELECT id, nombre, pestaña, activo, COALESCE(grupo, CASE WHEN id <= 15 THEN 'PRINCIPAL' ELSE 'APOYO' END) as grupo FROM operadores {where_ops} ORDER BY id")
            rows = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(rows)

        # 7. Cola de clientes para operador
        elif path == "/api/operator_queue":
            op_id = query.get("operator_id", [None])[0]
            if not op_id:
                conn.close()
                self.send_json({"error": "Falta operator_id"}, 400)
                return

            cur.execute("""
            SELECT 
                cli.id_llamada, cli.denunciante, cli.cedula, cli.telefono_1, cli.telefono_2,
                cli.municipio, cli.parroquia, cli.sector, cli.direccion, 
                COALESCE(MAX(c.tipo_contacto), cli.tipo_contacto) as tipo_contacto,
                MAX(c.fecha_generado) as fecha_aviso,
                COUNT(c.id) as num_casos,
                SUM(CASE WHEN c.estado_auditoria = 'GESTIONADO' AND c.devuelto_flag = 0 THEN 1 ELSE 0 END) as auditados_en_grupo,
                MAX(c.devuelto_flag) as has_devueltos,
                SUM(CASE WHEN c.devuelto_flag = 1 THEN 1 ELSE 0 END) as devueltos_count,
                MAX(CASE WHEN c.devuelto_flag = 1 THEN c.codigo_caso ELSE NULL END) as devuelto_codigo,
                MAX(CASE WHEN c.devuelto_flag = 1 THEN c.devuelto_motivo ELSE NULL END) as devuelto_motivo,
                GROUP_CONCAT(COALESCE(NULLIF(c.estatus_llamada, ''), 'PENDIENTE'), '|') as estatus_casos_lista
            FROM clientes cli
            JOIN casos c ON cli.id_llamada = c.id_llamada
            WHERE c.operador_id = ? AND (
                c.devuelto_flag = 1
                OR c.estado_auditoria IN ('PENDIENTE', 'DEVUELTO_CORRECCION')
                OR (c.estado_auditoria = 'GESTIONADO' AND DATE(c.actualizado_en) = DATE('now', '-4 hours'))
            )
            GROUP BY cli.id_llamada
            ORDER BY 
                has_devueltos DESC,
                (num_casos = auditados_en_grupo) ASC,
                (MAX(c.tipo_contacto) LIKE '%REASIGNADO%') DESC,
                MAX(CASE WHEN DATE(c.actualizado_en) = DATE('now', '-4 hours') THEN 1 ELSE 0 END) DESC,
                fecha_aviso DESC,
                num_casos DESC,
                cli.id_llamada
            """, (op_id,))
            clientes = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(clientes)

        # 8. Casos de un cliente (Casos devueltos primero, luego los más recientes)
        elif path == "/api/client_cases":
            id_llamada = query.get("id_llamada", [None])[0]
            if not id_llamada:
                conn.close()
                self.send_json({"error": "Falta id_llamada"}, 400)
                return

            cur.execute("""
            SELECT * FROM casos 
            WHERE id_llamada = ? 
            ORDER BY devuelto_flag DESC, fecha_generado DESC, id DESC
            """, (id_llamada,))
            casos = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(casos)

        # Lista detallada de operadores para el módulo de Reasignación Rápida
        elif path == "/api/supervisor/operators_reassign_info":
            cur.execute("""
            SELECT 
                o.id, 
                o.nombre,
                COALESCE(o.grupo, CASE WHEN o.id <= 15 THEN 'PRINCIPAL' ELSE 'APOYO' END) as grupo,
                COUNT(DISTINCT CASE WHEN (c.estatus_llamada IS NULL OR c.estatus_llamada = '') THEN c.id_llamada END) as pendientes_llamadas,
                COUNT(CASE WHEN (c.estatus_llamada IS NULL OR c.estatus_llamada = '') THEN 1 END) as pendientes_casos
            FROM operadores o
            LEFT JOIN casos c ON o.id = c.operador_id
            GROUP BY o.id, o.nombre
            ORDER BY o.id
            """)
            ops = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(ops)

        # 9. Inconsistencias para supervisor
        elif path == "/api/supervisor/inconsistencias":
            cur.execute("""
            SELECT c.*, o.nombre as operador_nombre
            FROM casos c
            JOIN operadores o ON c.operador_id = o.id
            WHERE (c.inconsistencia_flag = 1 OR c.estatus_llamada = 'RECATEGORIZAR')
              AND c.devuelto_flag = 0
              AND (c.inconsistencia_aprobada = 0 OR c.inconsistencia_aprobada IS NULL)
              AND COALESCE(c.estatus_llamada, '') != 'RECATEGORIZADO (APROBADO)' 
            ORDER BY c.actualizado_en DESC
            """)
            rows = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(rows)

        # Listar casos de Consecutivos en Línea / Pegasus y Casos Por Atender
        elif path == "/api/consecutivos_list":
            inc_todos = query.get("incluir_todos", ["0"])[0] == "1"
            where_clause = "WHERE (c.consecutivo_linea = 1 OR c.estatus_llamada = 'POR ATENDER')" if inc_todos else "WHERE c.consecutivo_linea = 1"
            cur.execute(f"""
            SELECT c.*, o.nombre as operador_nombre
            FROM casos c
            LEFT JOIN operadores o ON c.operador_id = o.id
            {where_clause}
            ORDER BY c.consecutivo_impreso ASC, c.consecutivo_aprobado DESC, c.actualizado_en DESC, c.id DESC
            """)
            rows = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(rows)

        # Consecutivos en Línea: Contador de Pendientes y Aprobados
        elif path == "/api/consecutivos_pendientes_count":
            inc_todos = query.get("incluir_todos", ["0"])[0] == "1"
            base_where = "(consecutivo_linea = 1 OR estatus_llamada = 'POR ATENDER')" if inc_todos else "consecutivo_linea = 1"
            cur.execute(f"SELECT COUNT(*) FROM casos WHERE {base_where} AND (consecutivo_aprobado = 0 OR consecutivo_aprobado IS NULL) AND (consecutivo_impreso = 0 OR consecutivo_impreso IS NULL)")
            p = cur.fetchone()[0]
            cur.execute(f"SELECT COUNT(*) FROM casos WHERE {base_where} AND consecutivo_aprobado = 1 AND (consecutivo_impreso = 0 OR consecutivo_impreso IS NULL)")
            aprob = cur.fetchone()[0]
            cur.execute(f"SELECT COUNT(*) FROM casos WHERE {base_where} AND consecutivo_impreso = 1")
            desp = cur.fetchone()[0]
            cur.execute(f"SELECT COUNT(*) FROM casos WHERE {base_where}")
            tot = cur.fetchone()[0]
            conn.close()
            self.send_json({"pendientes": p, "aprobados": aprob, "despachados": desp, "total": tot})

        # Buscar postes, medidores o sectores predictivos en el padrón
        elif path == "/api/buscar_postes":
            q = (query.get("q", [""])[0] or "").strip().upper()
            modo = (query.get("modo", [""])[0] or "").strip().lower()
            if len(q) < 3:
                conn.close()
                self.send_json([])
                return
            pconn = get_padron_db()
            if not pconn:
                conn.close()
                self.send_json([])
                return
            try:
                pcur = pconn.cursor()
                if modo == "sector":
                    palabras = [p for p in re.split(r"[\s,]+", q) if len(p) >= 2][:4]
                    if not palabras:
                        res = []
                    else:
                        where_parts = ["(UPPER(COALESCE(sector,'')) LIKE ? OR UPPER(COALESCE(calle,'')) LIKE ?)" for _ in palabras]
                        params = []
                        for p in palabras:
                            like_p = f"%{p}%"
                            params.extend([like_p, like_p])
                        sql = f"""
                            SELECT DISTINCT ubt, medidor, suscriptor, sector, calle, cuenta
                            FROM padron_postes
                            WHERE {' AND '.join(where_parts)}
                            GROUP BY ubt, sector, calle
                            LIMIT 15
                        """
                        pcur.execute(sql, params)
                        res = [dict(r) for r in pcur.fetchall()]
                elif q[0].isdigit():
                    pcur.execute("""
                        SELECT DISTINCT ubt, medidor, suscriptor, sector, calle, cuenta
                        FROM padron_postes
                        WHERE medidor LIKE ?
                        LIMIT 15
                    """, (f"{q}%",))
                    res = [dict(r) for r in pcur.fetchall()]
                else:
                    pcur.execute("""
                        SELECT DISTINCT ubt, medidor, suscriptor, sector, calle, cuenta
                        FROM padron_postes
                        WHERE ubt LIKE ?
                        LIMIT 15
                    """, (f"{q}%",))
                    res = [dict(r) for r in pcur.fetchall()]
                pconn.close()
            except Exception as e:
                res = []
            conn.close()
            self.send_json(res)

        # Validar si poste o medidor existen exactamente en el padrón (Requisito estricto CAT)
        elif path == "/api/validar_poste":
            ubt = (query.get("ubt", [""])[0] or "").strip().upper()
            medidor = (query.get("medidor", [""])[0] or "").strip()
            valido = False
            ubt_encontrada = ""
            medidor_encontrado = ""
            pconn = get_padron_db()
            if pconn:
                try:
                    pcur = pconn.cursor()
                    if ubt:
                        r = pcur.execute("SELECT ubt, medidor FROM padron_postes WHERE ubt = ? LIMIT 1", (ubt,)).fetchone()
                        if r:
                            valido = True
                            ubt_encontrada = r["ubt"]
                            medidor_encontrado = r["medidor"]
                    if not valido and medidor:
                        r = pcur.execute("SELECT ubt, medidor FROM padron_postes WHERE medidor = ? LIMIT 1", (medidor,)).fetchone()
                        if r:
                            valido = True
                            ubt_encontrada = r["ubt"]
                            medidor_encontrado = r["medidor"]
                    pconn.close()
                except Exception as e:
                    valido = False
            conn.close()
            self.send_json({"valido": valido, "ubt": ubt_encontrada, "medidor": medidor_encontrado})
            return

        # Exportar Consecutivos en Línea a Excel (write_only streaming para bajo consumo de RAM)
        elif path == "/api/export_consecutivos_linea":
            tipo = query.get("tipo", ["aprobados"])[0]
            now_dt = get_vet_time()
            fecha_str = now_dt.strftime("%Y-%m-%d %H:%M:%S")
            fecha_tag = now_dt.strftime("%Y%m%d_%H%M%S")

            inc_todos = query.get("incluir_todos", ["0"])[0] == "1"
            base_where = "(c.consecutivo_linea = 1 OR c.estatus_llamada = 'POR ATENDER')" if inc_todos else "c.consecutivo_linea = 1"
            where_sql = f"WHERE {base_where}"
            if tipo in ["pendientes", "aprobados"]:
                where_sql += " AND (c.consecutivo_impreso = 0 OR c.consecutivo_impreso IS NULL)"
            elif tipo == "hoy":
                today_tag = now_dt.strftime("%Y-%m-%d")
                where_sql += f" AND (c.actualizado_en LIKE '{today_tag}%' OR c.consecutivo_fecha_impresion LIKE '{today_tag}%' OR c.fecha_contacto = '{today_tag}' OR c.consecutivo_aprobado_fecha LIKE '{today_tag}%')"
            elif tipo == "todos":
                pass

            tmp_xlsx = None
            try:
                cur.execute(f"""
                SELECT c.*, o.nombre as operador_nombre
                FROM casos c
                LEFT JOIN operadores o ON c.operador_id = o.id
                {where_sql}
                ORDER BY c.actualizado_en DESC, c.municipio, c.parroquia
                """)
                first_batch = cur.fetchmany(500)

                # Protección: Si no hay casos, responder con aviso amigable para no descargar un archivo vacío
                if not first_batch:
                    conn.close()
                    self.send_response(200)
                    self.send_header('Content-Type', 'text/html; charset=utf-8')
                    self.end_headers()
                    html_err = f"""
                    <!DOCTYPE html>
                    <html lang="es">
                    <head>
                        <meta charset="utf-8">
                        <title>Sin Casos para Descargar</title>
                        <style>
                            body {{ font-family: system-ui, -apple-system, sans-serif; background: #0b1329; color: #f8fafc; display: flex; align-items: center; justify-content: center; height: 100vh; margin: 0; }}
                            .card {{ background: #1e293b; border: 1px solid #334155; border-radius: 20px; padding: 40px 30px; max-width: 500px; text-align: center; box-shadow: 0 25px 50px -12px rgba(0,0,0,0.5); }}
                            h2 {{ color: #f59e0b; margin: 15px 0 10px; font-size: 22px; }}
                            p {{ color: #94a3b8; font-size: 14px; line-height: 1.6; }}
                            .btn {{ background: #f59e0b; color: #020617; font-weight: 800; border: none; padding: 12px 24px; border-radius: 12px; cursor: pointer; margin-top: 20px; font-size: 13px; }}
                            .btn:hover {{ background: #fbbf24; }}
                        </style>
                    </head>
                    <body>
                        <div class="card">
                            <div style="font-size: 48px;">⚠️</div>
                            <h2>No Hay Casos para Descargar</h2>
                            <p>
                                No se encontraron casos en estado <b>APROBADO</b> pendientes de descarga ({tipo}).<br><br>
                                Recuerda ingresar a la pestaña <b>Consecutivos</b> en el panel de Supervisor y presionar el botón <b>✅ Aceptar</b> en los casos verificados antes de generar el reporte.
                            </p>
                            <button class="btn" onclick="window.close()">ENTENDIDO - CERRAR</button>
                        </div>
                    </body>
                    </html>
                    """
                    self.wfile.write(html_err.encode("utf-8"))
                    return

                case_ids_to_mark = []
                with _export_lock:
                    wb = openpyxl.Workbook(write_only=True)
                    ws = wb.create_sheet(title="Consecutivos Campo")

                    headers = [
                        "N°", "ID_CASO", "CÓDIGO CASO", "OPERADOR", "MUNICIPIO", "PARROQUIA",
                        "SECTOR", "DIRECCIÓN", "POSTE CONFIRMADO", "POSTE DETECTADO", "N° MEDIDOR",
                        "DENUNCIANTE", "CÉDULA", "TELÉFONO 1", "TELÉFONO 2",
                        "ESTATUS LLAMADA", "¿PERSISTE?", "REQUIERE CAMPO", "FECHA CONTACTO",
                        "CATEGORÍA", "OBSERVACIÓN DETALLADA / NOVEDAD", "FECHA DESPACHO"
                    ]
                    font_head = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                    fill_head = PatternFill(start_color="D97706", end_color="D97706", fill_type="solid")
                    align_head = Alignment(horizontal="center", vertical="center")
                    header_cells = []
                    for h in headers:
                        cell = WriteOnlyCell(ws, value=h)
                        cell.font = font_head
                        cell.fill = fill_head
                        cell.alignment = align_head
                        header_cells.append(cell)
                    ws.append(header_cells)

                    idx = 0
                    batch = first_batch
                    while batch:
                        for r in batch:
                            idx += 1
                            case_ids_to_mark.append(r["id"])
                            ws.append([
                                idx,
                                r["id"],
                                r["codigo_caso"],
                                r["operador_nombre"],
                                r["municipio"],
                                r["parroquia"],
                                r["sector"],
                                r["direccion"],
                                r["poste_confirmado"] or "",
                                r["poste_detectado"] or "",
                                r["numero_medidor"] or "",
                                r["denunciante"],
                                r["cedula"],
                                r["telefono_1"],
                                r["telefono_2"],
                                r["estatus_llamada"],
                                r["persiste"],
                                r["requiere_campo"],
                                r["fecha_contacto"],
                                r["categoria_homologada"],
                                r["observaciones"],
                                r["consecutivo_fecha_impresion"] or fecha_str
                            ])
                        batch = cur.fetchmany(500)

                    if tipo in ["pendientes", "aprobados"] and case_ids_to_mark:
                        for i_ch in range(0, len(case_ids_to_mark), 500):
                            ch = case_ids_to_mark[i_ch:i_ch + 500]
                            placeholders = ",".join(["?"] * len(ch))
                            cur.execute(f"""
                            UPDATE casos SET 
                                consecutivo_impreso = 1,
                                consecutivo_fecha_impresion = ?
                            WHERE id IN ({placeholders})
                            """, [fecha_str] + ch)
                        conn.commit()
                        mark_db_dirty()

                    conn.close()
                    fd, tmp_xlsx = tempfile.mkstemp(suffix=".xlsx")
                    os.close(fd)
                    wb.save(tmp_xlsx)
                    wb.close()

                file_size = os.path.getsize(tmp_xlsx)
                filename = f"CONSECUTIVOS_LINEA_{fecha_tag}.xlsx"
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition', f'attachment; filename="{filename}"')
                self.send_header('Content-Length', str(file_size))
                self.send_header('Access-Control-Allow-Origin', '*')
                self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
                self.end_headers()
                with open(tmp_xlsx, "rb") as f_xlsx:
                    while True:
                        chunk = f_xlsx.read(65536)
                        if not chunk:
                            break
                        self.wfile.write(chunk)
                return
            finally:
                if tmp_xlsx and os.path.exists(tmp_xlsx):
                    try:
                        os.remove(tmp_xlsx)
                    except Exception:
                        pass
                gc.collect()

        # 9.1 Cola de verificacion de casos desestimados (Control de Calidad)
        elif path == "/api/desestimados_verificacion_queue":
            cur.execute("""
            SELECT 
                c.id, c.codigo_caso, c.id_llamada, c.operador_id, o.nombre as operador_origen_nombre,
                c.denunciante, c.cedula, c.telefono_1, c.telefono_2, c.municipio, c.parroquia, c.sector, c.direccion,
                c.categoria_homologada, c.subcategoria, c.descripcion_reporte,
                c.estatus_llamada, c.observaciones, c.fecha_contacto, c.actualizado_en
            FROM casos c
            LEFT JOIN operadores o ON c.operador_id = o.id
            WHERE c.estatus_llamada = 'DESESTIMAR' 
              AND (c.desestimado_verificado IS NULL OR c.desestimado_verificado = 0)
              AND (c.desestimado_aprobado IS NULL OR c.desestimado_aprobado = 0)
            ORDER BY c.actualizado_en DESC, c.id DESC
            """)
            casos = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(casos)
            return

        # 9.2 Estadisticas de reincidencia de desestimaciones no procedentes
        elif path == "/api/reincidencia_desestimados_stats":
            cur.execute("""
            SELECT 
                o.id as operador_id,
                o.nombre as operador_nombre,
                COUNT(c.id) as total_improcedentes,
                MAX(c.actualizado_en) as ultimo_caso_fecha
            FROM casos c
            JOIN operadores o ON c.desestimado_operador_origen = o.id
            WHERE c.desestimado_improcedente_flag = 1
            GROUP BY o.id, o.nombre
            ORDER BY total_improcedentes DESC, ultimo_caso_fecha DESC
            LIMIT 7
            """)
            stats = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(stats)
            return

        # 10. Buscador de casos
        elif path == "/api/search_case":
            term = query.get("q", [""])[0].strip()
            if not term:
                conn.close()
                self.send_json([])
                return
            q_like = f"%{term}%"
            cur.execute("""
            SELECT c.*, o.nombre as operador_nombre
            FROM casos c
            JOIN operadores o ON c.operador_id = o.id
            WHERE c.codigo_caso LIKE ? OR c.cedula LIKE ? OR c.denunciante LIKE ? OR c.telefono_1 LIKE ?
            LIMIT 50
            """, (q_like, q_like, q_like, q_like))
            rows = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(rows)

        # Exportar Consolidado General (.xlsx) en modo streaming write_only (bajo consumo de RAM)
        elif path == "/api/export_excel":
            tmp_xlsx = None
            try:
                with _export_lock:
                    wb = openpyxl.Workbook(write_only=True)
                    ws = wb.create_sheet(title="Casos y Auditoría")

                    headers = [
                        "OPERADOR", "ESTADO_AUDITORIA", "ID_LLAMADA", "CASO_NRO", "MUNICIPIO", "PARROQUIA",
                        "CEDULA", "DENUNCIANTE", "TELEFONO_1", "TELEFONO_2", "SECTOR", "DIRECCION",
                        "POSTE_DETECTADO", "CODIGO_CASO", "FECHA_GENERADO", "CATEGORIA_HOMOLOGADA",
                        "SUBCATEGORIA", "DESCRIPCION_REPORTE", "ESTATUS_LLAMADA", "¿ESTE_CASO_PERSISTE?",
                        "REQUIERE_CAMPO", "FECHA_CONTACTO", "OBSERVACIONES", "POSTE_CONFIRMADO",
                        "INCONSISTENCIA_ALERTA", "MOTIVO_INCONSISTENCIA", "CONSECUTIVO_LINEA"
                    ]
                    font_head = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                    fill_head = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
                    align_head = Alignment(horizontal="center", vertical="center")
                    header_cells = []
                    for h in headers:
                        cell = WriteOnlyCell(ws, value=h)
                        cell.font = font_head
                        cell.fill = fill_head
                        cell.alignment = align_head
                        header_cells.append(cell)
                    ws.append(header_cells)

                    cur.execute("""
                    SELECT
                        o.nombre, c.estado_auditoria, c.id_llamada, c.caso_nro,
                        c.municipio, c.parroquia, c.cedula, c.denunciante, c.telefono_1,
                        c.telefono_2, c.sector, c.direccion, c.poste_detectado, c.codigo_caso,
                        c.fecha_generado, c.categoria_homologada, c.subcategoria, c.descripcion_reporte,
                        c.estatus_llamada, c.persiste, c.requiere_campo, c.fecha_contacto,
                        c.observaciones, c.poste_confirmado, c.inconsistencia_flag,
                        c.inconsistencia_motivo, c.consecutivo_linea
                    FROM casos c
                    JOIN operadores o ON c.operador_id = o.id
                    ORDER BY c.operador_id, c.id_llamada
                    """)
                    while True:
                        batch = cur.fetchmany(500)
                        if not batch:
                            break
                        for r in batch:
                            ws.append([
                                r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8],
                                r[9], r[10], r[11], r[12], r[13], r[14], r[15], r[16], r[17],
                                r[18], r[19], r[20], r[21], r[22], r[23],
                                "SÍ" if r[24] else "NO", r[25], "SÍ" if r[26] else "NO"
                            ])

                    conn.close()
                    fd, tmp_xlsx = tempfile.mkstemp(suffix=".xlsx")
                    os.close(fd)
                    wb.save(tmp_xlsx)
                    wb.close()

                file_size = os.path.getsize(tmp_xlsx)
                fecha_tag = get_vet_time().strftime("%Y%m%d_%H%M%S")
                filename = f"CONSOLIDADO_SALA_SITUACIONAL_{fecha_tag}.xlsx"
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition', f'attachment; filename="{filename}"')
                self.send_header('Content-Length', str(file_size))
                self.send_header('Access-Control-Allow-Origin', '*')
                self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
                self.end_headers()
                with open(tmp_xlsx, "rb") as f_xlsx:
                    while True:
                        chunk = f_xlsx.read(65536)
                        if not chunk:
                            break
                        self.wfile.write(chunk)
                return
            finally:
                if tmp_xlsx and os.path.exists(tmp_xlsx):
                    try:
                        os.remove(tmp_xlsx)
                    except Exception:
                        pass
                gc.collect()

        # 11. Exportar Casos para Recategorizar (.xlsx) en modo streaming write_only
        elif path == "/api/export_recategorizacion":
            tmp_xlsx = None
            try:
                with _export_lock:
                    wb = openpyxl.Workbook(write_only=True)
                    ws = wb.create_sheet(title="Casos para Recategorizar")

                    headers = [
                        "CODIGO CASO", "FECHA ENVIO / AUDITORIA", "DIAS EN BANDEJA", "OPERADOR QUE AUDITO", "CEDULA", "DENUNCIANTE", "TELEFONO",
                        "MUNICIPIO", "PARROQUIA", "DIRECCION", "POSTE", "CATEGORIA ORIGINAL",
                        "ESTATUS MARCADO", "¿PERSISTE?", "¿REQUIERE CAMPO?", "OBSERVACIONES / TESTIMONIO",
                        "MOTIVO INCONSISTENCIA DETECTADA"
                    ]
                    font_head = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                    fill_head = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
                    align_head = Alignment(horizontal="center", vertical="center")
                    header_cells = []
                    for h in headers:
                        cell = WriteOnlyCell(ws, value=h)
                        cell.font = font_head
                        cell.fill = fill_head
                        cell.alignment = align_head
                        header_cells.append(cell)
                    ws.append(header_cells)

                    cur.execute("""
                    SELECT c.*, o.nombre as operador_nombre
                    FROM casos c
                    JOIN operadores o ON c.operador_id = o.id
                    WHERE (c.estatus_llamada = 'RECATEGORIZAR' OR c.inconsistencia_flag = 1)
                      AND (c.inconsistencia_aprobada = 0 OR c.inconsistencia_aprobada IS NULL)
                      AND COALESCE(c.estatus_llamada, '') != 'RECATEGORIZADO (APROBADO)'
                    ORDER BY c.actualizado_en DESC, c.municipio, c.parroquia
                    """)
                    hoy_dt = get_vet_time().date()
                    while True:
                        batch = cur.fetchmany(500)
                        if not batch:
                            break
                        for r in batch:
                            f_env = r["fecha_contacto"] or (str(r["actualizado_en"])[:10] if r["actualizado_en"] else "")
                            dias_b = ""
                            if f_env and len(f_env) >= 10:
                                try:
                                    d_env = datetime.strptime(f_env[:10], "%Y-%m-%d").date()
                                    dias_b = max(0, (hoy_dt - d_env).days)
                                except Exception:
                                    pass
                            ws.append([
                                r["codigo_caso"], f_env, dias_b, r["operador_nombre"], r["cedula"], r["denunciante"], r["telefono_1"],
                                r["municipio"], r["parroquia"], r["direccion"], r["poste_confirmado"] or r["poste_detectado"],
                                r["categoria_homologada"], r["estatus_llamada"], r["persiste"], r["requiere_campo"],
                                r["observaciones"], r["inconsistencia_motivo"]
                            ])

                    conn.close()
                    fd, tmp_xlsx = tempfile.mkstemp(suffix=".xlsx")
                    os.close(fd)
                    wb.save(tmp_xlsx)
                    wb.close()

                file_size = os.path.getsize(tmp_xlsx)
                fecha_tag = get_vet_time().strftime("%Y%m%d_%H%M%S")
                filename = f"CASOS_PARA_RECATEGORIZAR_{fecha_tag}.xlsx"
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition', f'attachment; filename="{filename}"')
                self.send_header('Content-Length', str(file_size))
                self.send_header('Access-Control-Allow-Origin', '*')
                self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
                self.end_headers()
                with open(tmp_xlsx, "rb") as f_xlsx:
                    while True:
                        chunk = f_xlsx.read(65536)
                        if not chunk:
                            break
                        self.wfile.write(chunk)
                return
            finally:
                if tmp_xlsx and os.path.exists(tmp_xlsx):
                    try:
                        os.remove(tmp_xlsx)
                    except Exception:
                        pass
                gc.collect()

        # 12. Listar Casos Desestimados para Supervisor
        elif path == "/api/supervisor/desestimados":
            cur.execute("""
            SELECT c.*, o.nombre as operador_nombre
            FROM casos c
            JOIN operadores o ON c.operador_id = o.id
            WHERE (c.estatus_llamada = 'DESESTIMAR' OR c.persiste = 'DESESTIMAR')
              AND c.devuelto_flag = 0
              AND (c.desestimado_aprobado = 0 OR c.desestimado_aprobado IS NULL)
            ORDER BY c.actualizado_en DESC, c.id DESC
            """)
            rows = [dict(r) for r in cur.fetchall()]
            conn.close()
            self.send_json(rows)

        # 13. Exportar Casos Desestimados a Excel (.xlsx) en modo streaming write_only
        elif path == "/api/export_desestimados":
            tmp_xlsx = None
            try:
                with _export_lock:
                    wb = openpyxl.Workbook(write_only=True)
                    ws = wb.create_sheet(title="Casos Desestimados")

                    headers = [
                        "CODIGO CASO", "OPERADOR QUE DESESTIMO", "FECHA CONTACTO", "CEDULA", "DENUNCIANTE",
                        "TELEFONO 1", "TELEFONO 2", "MUNICIPIO", "PARROQUIA", "DIRECCION",
                        "POSTE", "CATEGORIA ORIGINAL", "SUBCATEGORIA", "DESCRIPCION ORIGINAL",
                        "ESTATUS", "¿PERSISTE?", "OBSERVACIONES / MOTIVO DESESTIMACION", "FECHA ACTUALIZADO"
                    ]
                    font_head = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                    fill_head = PatternFill(start_color="991B1B", end_color="991B1B", fill_type="solid")
                    align_head = Alignment(horizontal="center", vertical="center")
                    header_cells = []
                    for h in headers:
                        cell = WriteOnlyCell(ws, value=h)
                        cell.font = font_head
                        cell.fill = fill_head
                        cell.alignment = align_head
                        header_cells.append(cell)
                    ws.append(header_cells)

                    cur.execute("""
                    SELECT c.*, o.nombre as operador_nombre
                    FROM casos c
                    JOIN operadores o ON c.operador_id = o.id
                    WHERE c.estatus_llamada = 'DESESTIMAR' OR c.persiste = 'DESESTIMAR'
                    ORDER BY c.actualizado_en DESC, c.municipio, c.parroquia
                    """)
                    while True:
                        batch = cur.fetchmany(500)
                        if not batch:
                            break
                        for r in batch:
                            ws.append([
                                r["codigo_caso"], r["operador_nombre"], r["fecha_contacto"], r["cedula"], r["denunciante"],
                                r["telefono_1"], r["telefono_2"], r["municipio"], r["parroquia"], r["direccion"],
                                r["poste_confirmado"] or r["poste_detectado"], r["categoria_homologada"], r["subcategoria"],
                                r["descripcion_reporte"], r["estatus_llamada"], r["persiste"], r["observaciones"],
                                r["actualizado_en"]
                            ])

                    conn.close()
                    fd, tmp_xlsx = tempfile.mkstemp(suffix=".xlsx")
                    os.close(fd)
                    wb.save(tmp_xlsx)
                    wb.close()

                file_size = os.path.getsize(tmp_xlsx)
                fecha_tag = get_vet_time().strftime("%Y%m%d_%H%M%S")
                filename = f"CASOS_DESESTIMADOS_{fecha_tag}.xlsx"
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition', f'attachment; filename="{filename}"')
                self.send_header('Content-Length', str(file_size))
                self.send_header('Access-Control-Allow-Origin', '*')
                self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
                self.end_headers()
                with open(tmp_xlsx, "rb") as f_xlsx:
                    while True:
                        chunk = f_xlsx.read(65536)
                        if not chunk:
                            break
                        self.wfile.write(chunk)
                return
            finally:
                if tmp_xlsx and os.path.exists(tmp_xlsx):
                    try:
                        os.remove(tmp_xlsx)
                    except Exception:
                        pass
                gc.collect()

        else:
            conn.close()
            self.send_json({"error": "Endpoint no encontrado"}, 404)

    def handle_api_post(self, path, data):
        if path == "/api/backup_now":
            res = backup_db_to_github(reason="manual")
            self.send_json(res, 200 if res.get("ok") else 400)
            return

        # Candado horario (6:00 PM a 6:00 AM VET): solo visualización para operadores; Supervisor queda 24/7
        if path in ("/api/save_call", "/api/desestimado_verificar") and is_operator_write_blocked():
            self.send_json({
                "success": False,
                "readonly": True,
                "error": "Sistema en modo solo visualización (horario de operadores: 6:00 AM a 6:00 PM VET). A partir de las 6:00 AM se habilita automáticamente."
            }, 403)
            return

        mark_db_dirty()
        conn = get_db()
        cur = conn.cursor()

        # Verificacion de casos desestimados (Control de Calidad)
        if path == "/api/desestimado_verificar":
            caso_id = data.get("caso_id")
            accion = data.get("accion", "CONFIRMAR_DESESTIMADO") # CONFIRMAR_DESESTIMADO o GESTIONAR_VALIDO
            validador_id = int(data.get("operador_validador_id", 1))
            now_str = get_vet_time().strftime("%Y-%m-%d %H:%M:%S")

            if not caso_id:
                conn.close()
                self.send_json({"error": "Falta caso_id"}, 400)
                return

            c_row = cur.execute("SELECT operador_id, codigo_caso, denunciante FROM casos WHERE id = ?", (caso_id,)).fetchone()
            if not c_row:
                conn.close()
                self.send_json({"error": "Caso no encontrado"}, 404)
                return

            orig_op_id = c_row[0]

            if accion == "CONFIRMAR_DESESTIMADO":
                cur.execute("""
                UPDATE casos SET 
                    desestimado_verificado = 1,
                    actualizado_en = ?
                WHERE id = ?
                """, (now_str, caso_id))
                detalle = f"Auditoria confirmo desestimacion del caso #{caso_id}. Pasa a supervisor."
            else:
                # GESTIONAR_VALIDO: El cliente contesto y se realizo la gestion real
                nuevo_estatus = data.get("estatus_llamada", "ATENDIDO")
                persiste = data.get("persiste", "NO")
                req_campo = data.get("requiere_campo", "NO")
                obs_val = data.get("observaciones", "Gestion directa por verificacion")
                full_obs = f"[VERIFICADO EN SALA]: {obs_val}"
                fecha_cont = get_vet_time().strftime("%Y-%m-%d")

                cur.execute("""
                UPDATE casos SET 
                    estatus_llamada = ?,
                    persiste = ?,
                    requiere_campo = ?,
                    observaciones = ?,
                    estado_auditoria = 'GESTIONADO',
                    fecha_contacto = ?,
                    desestimado_improcedente_flag = 1,
                    desestimado_operador_origen = ?,
                    operador_validador_id = ?,
                    actualizado_en = ?
                WHERE id = ?
                """, (nuevo_estatus, persiste, req_campo, full_obs, fecha_cont, orig_op_id, validador_id, now_str, caso_id))
                detalle = f"Auditoria verifico caso #{caso_id}: Se logro comunicacion real ({nuevo_estatus}). Marcada improcedencia a Op #{orig_op_id}."

            # Registrar en logs institucionales
            cur.execute("INSERT INTO logs (operador_id, tipo_accion, detalle) VALUES (?, 'VERIFICACION_CALIDAD', ?)", (validador_id, detalle))
            conn.commit()
            conn.close()
            self.send_json({"success": True, "status": "ok", "detalle": detalle})
            return

        # Guardar llamada
        if path == "/api/save_call":
            op_id = data.get("operador_id")
            cases_updates = data.get("cases", [])
            now_str = get_vet_time().strftime("%Y-%m-%d %H:%M:%S")

            if not op_id or not cases_updates:
                conn.close()
                self.send_json({"error": "Datos incompletos"}, 400)
                return

            cur.execute("UPDATE operadores SET ultima_actividad = ? WHERE id = ?", (now_str, op_id))
            op_row = cur.execute("SELECT nombre FROM operadores WHERE id = ?", (op_id,)).fetchone()
            op_nombre_real = op_row[0] if op_row else f"OP_{op_id}"
            warnings_total = []

            # Validación estricta CAT: Si se solicita crear Consecutivo en Línea, el poste o medidor DEBE coincidir con el padrón
            for cu in cases_updates:
                c_cons = int(cu.get("consecutivo_linea", 0))
                if c_cons == 1:
                    p_conf = (cu.get("poste_confirmado") or "").strip().upper()
                    m_conf = (cu.get("numero_medidor") or "").strip()
                    pconn = get_padron_db()
                    valido = False
                    if pconn:
                        try:
                            pcur = pconn.cursor()
                            if p_conf:
                                r = pcur.execute("SELECT 1 FROM padron_postes WHERE ubt = ? LIMIT 1", (p_conf,)).fetchone()
                                if r:
                                    valido = True
                            if not valido and m_conf:
                                r = pcur.execute("SELECT 1 FROM padron_postes WHERE medidor = ? LIMIT 1", (m_conf,)).fetchone()
                                if r:
                                    valido = True
                            pconn.close()
                        except Exception as e:
                            valido = False
                    if not valido:
                        conn.close()
                        self.send_json({
                            "success": False,
                            "error": f"BLOQUEO CAT: El poste '{p_conf}' o medidor '{m_conf}' NO existe en el Padrón oficial. El operador del CAT no podrá generar el consecutivo sin un registro válido. Seleccione un poste/medidor del predictivo o desactive el Consecutivo."
                        }, status=400)
                        return

            for cu in cases_updates:
                c_id = cu.get("id")
                est = cu.get("estatus_llamada")
                persiste = cu.get("persiste")
                campo = cu.get("requiere_campo")
                obs = cu.get("observaciones", "")
                poste_conf = cu.get("poste_confirmado", "")
                medidor_conf = (cu.get("numero_medidor") or "").strip()
                cat_hom = cu.get("categoria_homologada", "")

                warns = audit_case_coherence(cat_hom, est, persiste, campo, obs)
                incons_flag = 1 if len(warns) > 0 else 0
                incons_motivo = "; ".join(warns) if warns else None

                consecutivo_val = int(cu.get("consecutivo_linea", 0))
                cur.execute("""
                UPDATE casos SET 
                    estatus_llamada = ?,
                    persiste = ?,
                    requiere_campo = ?,
                    fecha_contacto = ?,
                    observaciones = ?,
                    poste_confirmado = ?,
                    numero_medidor = ?,
                    estado_auditoria = 'GESTIONADO',
                    inconsistencia_flag = ?,
                    inconsistencia_motivo = ?,
                    devuelto_flag = 0,
                    consecutivo_linea = ?,
                    operador_nombre = ?,
                    actualizado_en = ?
                WHERE id = ? AND operador_id = ?
                """, (est, persiste, campo, now_str[:10], obs, poste_conf, medidor_conf, incons_flag, incons_motivo, consecutivo_val, op_nombre_real, now_str, c_id, op_id))

                if warns:
                    warnings_total.extend(warns)

            first_case_code = cases_updates[0].get("codigo_caso", "CASO")
            cur.execute("""
            INSERT INTO logs (operador_id, tipo_accion, detalle)
            VALUES (?, 'REGISTRO_LLAMADA', ?)
            """, (op_id, f"Gestionó {len(cases_updates)} caso(s) [{first_case_code} - {cases_updates[0].get('estatus_llamada')}]"))

            conn.commit()
            conn.close()
            self.send_json({"success": True, "updated": len(cases_updates), "warnings": warnings_total})

        # Devolver caso
        elif path == "/api/supervisor/devolver":
            caso_id = data.get("caso_id")
            motivo = data.get("motivo", "Verificar datos de llamada")
            cur.execute("""
            UPDATE casos SET 
                devuelto_flag = 1,
                devuelto_motivo = ?,
                inconsistencia_flag = 0,
                inconsistencia_aprobada = 0,
                estado_auditoria = 'DEVUELTO_CORRECCION'
            WHERE id = ?
            """, (motivo, caso_id))
            cur.execute("INSERT INTO logs (operador_id, tipo_accion, detalle) VALUES (0, 'CASO_DEVUELTO', ?)",
                        (f"Supervisor devolvió caso #{caso_id} por: {motivo}",))
            conn.commit()
            conn.close()
            self.send_json({"success": True})

        # Devolver caso de consecutivo al operario
        elif path == "/api/supervisor/devolver_consecutivo":
            caso_id = data.get("caso_id")
            motivo = (data.get("motivo") or "").strip()
            if not motivo:
                motivo = "Supervisor devolvió caso: Verificar o corregir datos de poste o medidor para consecutivo"
            cur.execute("""
            UPDATE casos SET 
                consecutivo_linea = 0,
                devuelto_flag = 1,
                devuelto_motivo = ?,
                estado_auditoria = 'DEVUELTO_CORRECCION'
            WHERE id = ?
            """, (motivo, caso_id))
            cur.execute("INSERT INTO logs (operador_id, tipo_accion, detalle) VALUES (0, 'CONSECUTIVO_DEVUELTO', ?)",
                        (f"Supervisor devolvió caso #{caso_id} de consecutivos al operador por: {motivo}",))
            conn.commit()
            conn.close()
            self.send_json({"success": True})

        # Excluir caso del formato de consecutivos (sin desestimar caso)
        elif path == "/api/supervisor/excluir_consecutivo":
            caso_id = data.get("caso_id")
            cur.execute("""
            UPDATE casos SET 
                consecutivo_linea = 0
            WHERE id = ?
            """, (caso_id,))
            cur.execute("INSERT INTO logs (operador_id, tipo_accion, detalle) VALUES (0, 'CONSECUTIVO_EXCLUIDO', ?)",
                        (f"Supervisor excluyó caso #{caso_id} del formato de consecutivos de campo",))
            conn.commit()
            conn.close()
            self.send_json({"success": True})

        # Aprobar caso para consecutivo de campo (Visto Bueno del Supervisor)
        elif path == "/api/supervisor/aprobar_consecutivo":
            caso_id = data.get("caso_id")
            now_str = get_vet_time().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute("""
            UPDATE casos SET 
                consecutivo_aprobado = 1,
                consecutivo_aprobado_fecha = ?
            WHERE id = ?
            """, (now_str, caso_id))
            cur.execute("INSERT INTO logs (operador_id, tipo_accion, detalle) VALUES (0, 'CONSECUTIVO_APROBADO', ?)",
                        (f"Supervisor aprobó caso #{caso_id} para consecutivo de campo",))
            conn.commit()
            conn.close()
            self.send_json({"success": True})

        # Revertir aprobación de caso para consecutivo
        elif path == "/api/supervisor/revertir_consecutivo":
            caso_id = data.get("caso_id")
            cur.execute("""
            UPDATE casos SET 
                consecutivo_aprobado = 0,
                consecutivo_aprobado_fecha = NULL
            WHERE id = ?
            """, (caso_id,))
            cur.execute("INSERT INTO logs (operador_id, tipo_accion, detalle) VALUES (0, 'CONSECUTIVO_REVERTIDO', ?)",
                        (f"Supervisor revirtió aprobación del caso #{caso_id} de consecutivos",))
            conn.commit()
            conn.close()
            self.send_json({"success": True})

        # Aprobar en lote todos los casos pendientes para consecutivo
        elif path == "/api/supervisor/aprobar_todos_consecutivos":
            now_str = get_vet_time().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute("""
            UPDATE casos SET 
                consecutivo_aprobado = 1,
                consecutivo_aprobado_fecha = ?
            WHERE consecutivo_linea = 1 
              AND (consecutivo_aprobado = 0 OR consecutivo_aprobado IS NULL) 
              AND (consecutivo_impreso = 0 OR consecutivo_impreso IS NULL)
            """, (now_str,))
            afectados = cur.rowcount
            cur.execute("INSERT INTO logs (operador_id, tipo_accion, detalle) VALUES (0, 'CONSECUTIVOS_APROBAR_TODOS', ?)",
                        (f"Supervisor aprobó {afectados} casos pendientes para consecutivo de campo",))
            conn.commit()
            conn.close()
            self.send_json({"success": True, "count": afectados})

        # Modificar nombre / estatus del operador
        elif path == "/api/supervisor/update_operator":
            op_id = data.get("operador_id")
            nombre = (data.get("nombre") or "").strip().upper()
            activo = 1 if data.get("activo", True) else 0

            if not op_id or not nombre:
                conn.close()
                self.send_json({"error": "Faltan datos obligatorios (operador_id, nombre)"}, 400)
                return

            pestaña = f"OP{str(op_id).zfill(2)} - {nombre}"

            try:
                cur.execute("""
                UPDATE operadores 
                SET nombre = ?, pestaña = ?, activo = ?
                WHERE id = ?
                """, (nombre, pestaña, activo, op_id))

                cur.execute("""
                INSERT INTO logs (operador_id, tipo_accion, detalle)
                VALUES (?, 'OPERADOR_MODIFICADO', ?)
                """, (op_id, f"Supervisor actualizó nombre del Operador #{op_id} a '{nombre}' (Activo: {activo})"))

                conn.commit()
            except sqlite3.IntegrityError:
                conn.rollback()
                conn.close()
                self.send_json({"error": f"Ya existe un operador llamado '{nombre}'. Use un nombre distinto."}, 409)
                return
            conn.close()
            self.send_json({"success": True, "operador_id": op_id, "nombre": nombre, "pestaña": pestaña, "activo": activo})

        # Limpiar todas las llamadas de prueba (DESHABILITADO POR SEGURIDAD)
        elif path == "/api/supervisor/reset_test_data":
            conn.close()
            self.send_json({"error": "Función de reseteo deshabilitada por seguridad de producción"}, 403)
            return
            self.send_json({"success": True, "message": "Base de datos restaurada a cero. Todos los casos listos en PENDIENTE."})

        # Reabrir caso desestimado (regresar al operador con aviso explícito de devolución)
        elif path == "/api/supervisor/reabrir_caso":
            caso_id = data.get("caso_id")
            motivo = (data.get("motivo") or "").strip()
            if not motivo:
                motivo = "Caso desestimado devuelto por Supervisor: Verificar y contactar nuevamente al denunciante"

            if not caso_id:
                conn.close()
                self.send_json({"error": "Falta caso_id"}, 400)
                return

            dev_texto = f"CASO DESESTIMADO DEVUELTO: {motivo}"

            cur.execute("""
            UPDATE casos SET 
                estatus_llamada = NULL,
                persiste = NULL,
                requiere_campo = NULL,
                estado_auditoria = 'DEVUELTO_CORRECCION',
                devuelto_flag = 1,
                devuelto_motivo = ?,
                inconsistencia_flag = 0,
                inconsistencia_motivo = NULL,
                observaciones = CASE 
                    WHEN observaciones IS NOT NULL AND observaciones != '' 
                    THEN observaciones || ' [Regresado por Supervisor: ' || ? || ']'
                    ELSE '[Regresado por Supervisor: ' || ? || ']'
                END,
                actualizado_en = NULL
            WHERE id = ?
            """, (dev_texto, motivo, motivo, caso_id))

            cur.execute("""
            INSERT INTO logs (operador_id, tipo_accion, detalle)
            VALUES (0, 'CASO_DEVUELTO', ?)
            """, (f"Supervisor regresó caso desestimado #{caso_id} al operario por: {motivo}",))

            conn.commit()
            conn.close()
            self.send_json({"success": True, "message": "Caso regresado al operario con aviso explícito de devolución."})

        # Aprobar / Ratificar caso desestimado
        elif path == "/api/supervisor/aprobar_desestimado":
            caso_id = data.get("caso_id")
            if not caso_id:
                conn.close()
                self.send_json({"error": "Falta caso_id"}, 400)
                return

            cur.execute("""
            UPDATE casos SET 
                desestimado_aprobado = 1,
                devuelto_flag = 0,
                estado_auditoria = 'GESTIONADO'
            WHERE id = ?
            """, (caso_id,))

            cur.execute("""
            INSERT INTO logs (operador_id, tipo_accion, detalle)
            VALUES (0, 'DESESTIMACION_APROBADA', ?)
            """, (f"Supervisor ratificó y aprobó desestimación del caso #{caso_id}",))

            conn.commit()
            conn.close()
            self.send_json({"success": True, "message": "Caso desestimado aprobado formalmente."})

        # Aprobar caso inconsistente
        elif path == "/api/supervisor/aprobar":
            caso_id = data.get("caso_id")
            cur.execute("""
            UPDATE casos SET 
                inconsistencia_flag = 0, 
                devuelto_flag = 0, 
                inconsistencia_aprobada = 1,
                inconsistencia_motivo = NULL,
                estatus_llamada = CASE WHEN estatus_llamada = 'RECATEGORIZAR' THEN 'RECATEGORIZADO (APROBADO)' ELSE estatus_llamada END,
                estado_auditoria = 'GESTIONADO'
            WHERE id = ?
            """, (caso_id,))
            conn.commit()
            conn.close()
            self.send_json({"success": True, "message": "Caso aprobado formalmente."})

        # Reasignación básica manual
        elif path == "/api/supervisor/reasignar":
            from_op = int(data.get("from_operador_id", 0))
            to_op = int(data.get("to_operador_id", 0))
            cant_clientes = int(data.get("cantidad_clientes", 10))

            cur.execute("""
            SELECT DISTINCT id_llamada
            FROM casos
            WHERE operador_id = ? AND estado_auditoria = 'PENDIENTE'
            LIMIT ?
            """, (from_op, cant_clientes))
            clientes_to_move = [r[0] for r in cur.fetchall() if r[0]]

            casos_movidos = 0
            if clientes_to_move:
                cur.execute("SELECT nombre FROM operadores WHERE id = ?", (to_op,))
                to_row = cur.fetchone()
                to_name = to_row[0] if to_row else f"OPERADOR {to_op}"

                placeholders = ",".join("?" for _ in clientes_to_move)
                cur.execute(f"SELECT COUNT(*) FROM casos WHERE id_llamada IN ({placeholders}) AND estado_auditoria = 'PENDIENTE'", clientes_to_move)
                casos_movidos = cur.fetchone()[0]

                cur.execute(f"UPDATE clientes SET operador_id = ?, tipo_contacto = 'CASO REASIGNADO' WHERE id_llamada IN ({placeholders})", [to_op] + clientes_to_move)
                cur.execute(f"UPDATE casos SET operador_id = ?, operador_nombre = ?, tipo_contacto = 'CASO REASIGNADO' WHERE id_llamada IN ({placeholders}) AND estado_auditoria = 'PENDIENTE'", [to_op, to_name] + clientes_to_move)
                cur.execute("INSERT INTO logs (operador_id, tipo_accion, detalle) VALUES (0, 'REASIGNACION', ?)",
                            (f"Supervisor reasignó {len(clientes_to_move)} clientes ({casos_movidos} casos) del Op #{from_op} al Op #{to_op} ({to_name})",))
                conn.commit()

            conn.close()
            self.send_json({
                "status": "ok",
                "success": True,
                "clientes_movidos": len(clientes_to_move),
                "reassigned_clients": len(clientes_to_move),
                "casos_movidos": casos_movidos
            })

        # MOTOR DE INGESTA, CRUCE Y ASIGNACIÓN INTELIGENTE CON MÚLTIPLES CRITERIOS
        elif path == "/api/supervisor/cross_and_assign":
            file_base64 = data.get("file_base64", "")
            file_path = data.get("file_path", "")
            active_ops = [int(x) for x in data.get("active_operator_ids", [])]
            criteria = data.get("criteria", "EQUILIBRADO") # EQUILIBRADO, POR_MUNICIPIO, POR_CATEGORIA_TX
            
            raw_bytes = None
            if file_base64:
                import base64
                if "," in file_base64:
                    file_base64 = file_base64.split(",", 1)[1]
                try:
                    raw_bytes = base64.b64decode(file_base64)
                except Exception as e:
                    conn.close()
                    self.send_json({"error": f"Error decodificando archivo Excel: {str(e)}"}, 400)
                    return
            elif file_path and os.path.exists(file_path):
                try:
                    with open(file_path, "rb") as f:
                        raw_bytes = f.read()
                except Exception:
                    pass

            if not raw_bytes:
                conn.close()
                self.send_json({"error": "No se recibió ningún archivo Excel (.xlsx) para cruzar."}, 400)
                return

            if not active_ops:
                conn.close()
                self.send_json({"error": "Debe seleccionar al menos un operador activo."}, 400)
                return

            try:
                import io
                # MOTOR DE LECTURA ULTRA-ROBUSTO MULTI-FORMATO
                rows_data = []
                wb_new = None

                # 1. Intento con openpyxl read_only=False (soluciona error de 'could not read stylesheet from None')
                try:
                    wb_new = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=False, data_only=True)
                    ws = wb_new[wb_new.sheetnames[0]]
                    rows_data = list(ws.iter_rows(values_only=True))
                except Exception:
                    # 2. Intento con openpyxl read_only=True
                    try:
                        wb_new = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
                        ws = wb_new[wb_new.sheetnames[0]]
                        rows_data = list(ws.iter_rows(values_only=True))
                    except Exception:
                        pass

                # 3. Fallback con pandas (para archivos .xls, .xlsx de VenApp/Pegasus)
                if not rows_data:
                    try:
                        import pandas as pd
                        df_temp = pd.read_excel(io.BytesIO(raw_bytes))
                        rows_data = [list(df_temp.columns)] + df_temp.values.tolist()
                    except Exception:
                        try:
                            import pandas as pd
                            dfs = pd.read_html(io.BytesIO(raw_bytes))
                            if dfs:
                                df_temp = dfs[0]
                                rows_data = [list(df_temp.columns)] + df_temp.values.tolist()
                        except Exception:
                            pass

                if not rows_data or len(rows_data) < 2:
                    conn.close()
                    self.send_json({"error": "No se pudo leer el archivo Excel. Verifica que contenga filas con datos."}, 400)
                    return

                raw_headers = [str(c).strip().upper() if c else "" for c in rows_data[0]]
                it = rows_data[1:]

                # Mapear columnas dinámicamente
                def get_col_idx(names):
                    for n in names:
                        if n in raw_headers: return raw_headers.index(n)
                    return -1

                idx_code = get_col_idx(["CODIGO CASO", "CODIGO_CASO", "CASO", "NRO CASO"])
                idx_ced = get_col_idx(["CEDULA", "CEDULA_IDENTIDAD", "CI"])
                idx_den = get_col_idx(["DENUNCIANTE", "NOMBRE_DENUNCIANTE", "SOLICITANTE"])
                idx_t1 = get_col_idx(["TELEFONO", "TELEFONO_1", "CELULAR"])
                idx_t2 = get_col_idx(["TELEFONO ALT", "TELEFONO_2", "TELEFONO_ALT"])
                idx_mun = get_col_idx(["MUNICIPIO"])
                idx_parr = get_col_idx(["PARROQ", "PARROQUIA"])
                idx_sec = get_col_idx(["COMUNIDAD", "SECTOR"])
                idx_dir = get_col_idx(["DIRECCION"])
                idx_desc = get_col_idx(["DESCRIP", "DESCRIPCION", "DESCRIPCION_REPORTE"])
                idx_cat = get_col_idx(["CATEGORIA HOMOLOGADA", "CATEGORIA_HOMOLOGADA", "CATEGORIA"])
                idx_sub = get_col_idx(["SUBCATEG", "SUBCATEGORIA"])
                idx_fgen = get_col_idx(["FECHA GENERADO", "FECHA_GENERADO", "FECHA"])

                if idx_code == -1:
                    if wb_new and hasattr(wb_new, 'close'): wb_new.close()
                    conn.close()
                    self.send_json({"error": "No se encontró la columna de Código de Caso en el archivo."}, 400)
                    return

                # Obtener todos los códigos ya en DB y su estatus
                cur.execute("SELECT codigo_caso, estatus_llamada FROM casos")
                db_cases_map = {r[0]: (r[1] or '') for r in cur.fetchall()}

                # Casos pendientes no atendidos en el nuevo archivo
                cases_to_assign = []
                nuevos_count = 0
                no_atendidos_previos = 0

                poste_regex = re.compile(r'poste\s*(?:n[o°º\.]*|num(?:ero)?\.?)?\s*([a-zA-Z0-9\-_/]+)', re.IGNORECASE)

                for r in it:
                    code_val = str(r[idx_code]).strip() if r[idx_code] else ""
                    if not code_val or code_val in ["None", ""]:
                        continue

                    prev_estatus = db_cases_map.get(code_val, None)

                    # Si ya estaba en DB y fue ATENDIDO o SOLVENTADO, no se reasigna
                    if prev_estatus in ["ATENDIDO", "ATENDIDO POR TERCEROS", "DESESTIMAR"]:
                        continue

                    is_nuevo = (prev_estatus is None)
                    if is_nuevo: nuevos_count += 1
                    else: no_atendidos_previos += 1

                    mun_val = str(r[idx_mun]).strip().upper() if idx_mun != -1 and r[idx_mun] else ""
                    parr_val = str(r[idx_parr]).strip().upper() if idx_parr != -1 and r[idx_parr] else ""
                    ced_val = str(r[idx_ced]).strip().upper() if idx_ced != -1 and r[idx_ced] else ""
                    den_val = str(r[idx_den]).strip().upper() if idx_den != -1 and r[idx_den] else ""
                    t1_val = format_phone(r[idx_t1]) if idx_t1 != -1 and r[idx_t1] else ""
                    t2_val = format_phone(r[idx_t2]) if idx_t2 != -1 and r[idx_t2] else ""
                    sec_val = str(r[idx_sec]).strip() if idx_sec != -1 and r[idx_sec] else ""
                    dir_val = str(r[idx_dir]).strip() if idx_dir != -1 and r[idx_dir] else ""
                    desc_val = str(r[idx_desc]).strip() if idx_desc != -1 and r[idx_desc] else ""
                    cat_val = str(r[idx_cat]).strip().upper().replace("TRAFO", "TX").replace("TRAFOS", "TX") if idx_cat != -1 and r[idx_cat] else ""
                    sub_val = str(r[idx_sub]).strip() if idx_sub != -1 and r[idx_sub] else ""
                    fgen_val = str(r[idx_fgen])[:10] if idx_fgen != -1 and r[idx_fgen] else ""

                    # Poste
                    m_p = poste_regex.search(f"{dir_val} {desc_val}")
                    poste_val = f"Poste {m_p.group(1)}" if m_p else ""

                    tipo_c = "PENDIENTE (PRIMER CONTACTO)" if is_nuevo else "REINTENTO (SIN COMUNICACION PREVIA)"

                    # Clave de cliente: SOLO agrupar si es el MISMO interlocutor (evita mezclar denunciantes distintos)
                    if ced_val and ced_val not in ["V0", "0", "V", "SIN CEDULA", "NONE"]:
                        ckey = ("CED", ced_val, den_val)
                    elif len(t1_val) >= 10 and den_val:
                        ckey = ("TEL_DEN", t1_val, den_val)
                    elif den_val:
                        ckey = ("DEN", den_val)
                    else:
                        ckey = ("CASO", code_val)

                    cases_to_assign.append({
                        "ckey": ckey,
                        "codigo_caso": code_val,
                        "tipo_contacto": tipo_c,
                        "municipio": mun_val,
                        "parroquia": parr_val,
                        "cedula": ced_val,
                        "denunciante": den_val,
                        "telefono_1": t1_val,
                        "telefono_2": t2_val,
                        "sector": sec_val,
                        "direccion": dir_val,
                        "poste_detectado": poste_val,
                        "fecha_generado": fgen_val,
                        "categoria_homologada": cat_val,
                        "subcategoria": sub_val,
                        "descripcion_reporte": desc_val,
                        "is_tx": ("TX" in cat_val or "TRANSFORMADOR" in cat_val)
                    })

                if wb_new and hasattr(wb_new, 'close'): wb_new.close()

                # Agrupar por denunciante
                groups = defaultdict(list)
                for c in cases_to_assign:
                    groups[c["ckey"]].append(c)

                # DISTRIBUCIÓN SEGÚN CRITERIO
                num_active = len(active_ops)
                op_buckets = {op_id: [] for op_id in active_ops}

                if criteria == "POR_CATEGORIA_TX":
                    # Mitad de operadores activos a TX, la otra mitad al resto
                    half = max(1, num_active // 2)
                    tx_ops = active_ops[:half]
                    other_ops = active_ops[half:] if len(active_ops) > 1 else active_ops

                    for ckey, items in groups.items():
                        has_tx = any(it["is_tx"] for it in items)
                        target_pool = tx_ops if has_tx else other_ops
                        # Asignar al que tenga menos
                        min_op = min(target_pool, key=lambda o: len(op_buckets[o]))
                        op_buckets[min_op].extend(items)

                elif criteria == "POR_MUNICIPIO":
                    # Reparto territorial
                    mun_groups = defaultdict(list)
                    for ckey, items in groups.items():
                        m = items[0]["municipio"]
                        mun_groups[m].append(items)

                    for m, m_items in mun_groups.items():
                        for items in m_items:
                            min_op = min(active_ops, key=lambda o: len(op_buckets[o]))
                            op_buckets[min_op].extend(items)
                else:
                    # EQUILIBRADO BALANCEADO (Por defecto)
                    # Reintentos primero, luego por volumen de casos
                    sorted_groups = sorted(groups.items(), key=lambda g: (-len(g[1]), g[1][0]["municipio"]))
                    for ckey, items in sorted_groups:
                        min_op = min(active_ops, key=lambda o: len(op_buckets[o]))
                        op_buckets[min_op].extend(items)

                # GUARDAR EN BASE DE DATOS
                now_s = get_vet_time().strftime("%Y-%m-%d %H:%M:%S")
                total_asignados = 0

                for op_id, assigned_items in op_buckets.items():
                    # Agrupar por ckey para generar ID_LLAMADA
                    op_client_groups = defaultdict(list)
                    for itm in assigned_items:
                        op_client_groups[itm["ckey"]].append(itm)

                    batch_ts = get_vet_time().strftime("%m%d%H%M")
                    for cli_idx, (ckey, itms) in enumerate(op_client_groups.items(), 1):
                        id_llamada_new = f"CALL-OP{op_id:02d}-{batch_ts}-{cli_idx:04d}"
                        first_it = itms[0]
                        tot_in_g = len(itms)

                        # Insertar cliente
                        cur.execute("""
                        INSERT OR REPLACE INTO clientes (id_llamada, operador_id, denunciante, cedula, telefono_1, telefono_2, municipio, parroquia, sector, direccion, tipo_contacto)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """, (id_llamada_new, op_id, first_it["denunciante"], first_it["cedula"], first_it["telefono_1"], first_it["telefono_2"], first_it["municipio"], first_it["parroquia"], first_it["sector"], first_it["direccion"], first_it["tipo_contacto"]))

                        for case_pos, itm in enumerate(itms, 1):
                            caso_nro_str = f"Caso {case_pos} de {tot_in_g}"
                            cur.execute("""
                            INSERT OR REPLACE INTO casos (
                                codigo_caso, id_llamada, operador_id, caso_nro, tipo_contacto,
                                municipio, parroquia, cedula, denunciante, telefono_1, telefono_2,
                                sector, direccion, poste_detectado, fecha_generado, categoria_homologada,
                                subcategoria, descripcion_reporte, estatus_llamada, persiste, requiere_campo,
                                estado_auditoria, actualizado_en
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL, NULL, NULL, 'PENDIENTE', ?)
                            """, (
                                itm["codigo_caso"], id_llamada_new, op_id, caso_nro_str, itm["tipo_contacto"],
                                itm["municipio"], itm["parroquia"], itm["cedula"], itm["denunciante"], itm["telefono_1"], itm["telefono_2"],
                                itm["sector"], itm["direccion"], itm["poste_detectado"], itm["fecha_generado"], itm["categoria_homologada"],
                                itm["subcategoria"], itm["descripcion_reporte"], now_s
                            ))
                            total_asignados += 1

                # Actualizar estado activo de operadores
                cur.execute("UPDATE operadores SET activo = 0")
                for op_id in active_ops:
                    cur.execute("UPDATE operadores SET activo = 1 WHERE id = ?", (op_id,))

                cur.execute("""
                INSERT INTO logs (operador_id, tipo_accion, detalle)
                VALUES (0, 'CRUCE_ASIGNACION', ?)
                """, (f"Supervisor cruzó archivo {os.path.basename(file_path)} y asignó {total_asignados} casos entre {num_active} operadores activos.",))

                conn.commit()
                conn.close()

                resumen_ops = {op_id: len(op_buckets[op_id]) for op_id in active_ops}
                self.send_json({
                    "success": True,
                    "nuevos_detectados": nuevos_count,
                    "reintentos_no_atendidos": no_atendidos_previos,
                    "total_asignados": total_asignados,
                    "operadores_activos": num_active,
                    "criterio": criteria,
                    "distribucion": resumen_ops
                })

            except Exception as e:
                conn.close()
                self.send_json({"error": f"Error procesando archivo: {str(e)}"}, 500)

        # Exportar Excel general (write_only streaming para bajo consumo de RAM)
        elif path == "/api/export_excel":
            out_file = os.path.join(WORKSPACE_DIR, "CONSOLIDADO_SALA_SITUACIONAL_EN_VIVO.xlsx")
            with _export_lock:
                wb = openpyxl.Workbook(write_only=True)
                ws = wb.create_sheet(title="Casos y Auditoría")

                headers = [
                    "OPERADOR", "ESTADO_AUDITORIA", "ID_LLAMADA", "CASO_NRO", "MUNICIPIO", "PARROQUIA",
                    "CEDULA", "DENUNCIANTE", "TELEFONO_1", "TELEFONO_2", "SECTOR", "DIRECCION",
                    "POSTE_DETECTADO", "CODIGO_CASO", "FECHA_GENERADO", "CATEGORIA_HOMOLOGADA",
                    "SUBCATEGORIA", "DESCRIPCION_REPORTE", "ESTATUS_LLAMADA", "¿ESTE_CASO_PERSISTE?",
                    "REQUIERE_CAMPO", "FECHA_CONTACTO", "OBSERVACIONES", "POSTE_CONFIRMADO",
                    "INCONSISTENCIA_ALERTA", "MOTIVO_INCONSISTENCIA"
                ]
                font_head = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                fill_head = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
                align_head = Alignment(horizontal="center", vertical="center")
                header_cells = []
                for h in headers:
                    cell = WriteOnlyCell(ws, value=h)
                    cell.font = font_head
                    cell.fill = fill_head
                    cell.alignment = align_head
                    header_cells.append(cell)
                ws.append(header_cells)

                cur.execute("""
                SELECT
                    o.nombre, c.estado_auditoria, c.id_llamada, c.caso_nro,
                    c.municipio, c.parroquia, c.cedula, c.denunciante, c.telefono_1,
                    c.telefono_2, c.sector, c.direccion, c.poste_detectado, c.codigo_caso,
                    c.fecha_generado, c.categoria_homologada, c.subcategoria, c.descripcion_reporte,
                    c.estatus_llamada, c.persiste, c.requiere_campo, c.fecha_contacto,
                    c.observaciones, c.poste_confirmado, c.inconsistencia_flag,
                    c.inconsistencia_motivo
                FROM casos c
                JOIN operadores o ON c.operador_id = o.id
                ORDER BY c.operador_id, c.id_llamada
                """)
                while True:
                    batch = cur.fetchmany(500)
                    if not batch:
                        break
                    for r in batch:
                        ws.append([
                            r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8],
                            r[9], r[10], r[11], r[12], r[13], r[14], r[15], r[16], r[17],
                            r[18], r[19], r[20], r[21], r[22], r[23],
                            "SÍ" if r[24] else "NO", r[25]
                        ])

                wb.save(out_file)
                wb.close()
                conn.close()
            gc.collect()
            self.send_json({"success": True, "file": out_file})

        else:
            conn.close()
            self.send_json({"error": "Endpoint POST no encontrado"}, 404)

if __name__ == "__main__":
    # Obtener IP local de la máquina automáticamente
    local_ips = []
    try:
        hostname = socket.gethostname()
        _, _, ips = socket.gethostbyname_ex(hostname)
        local_ips = [ip for ip in ips if not ip.startswith('127.')]
    except Exception:
        pass

    ip_display = local_ips[0] if local_ips else "IP_DE_ESTA_PC"

    socketserver.TCPServer.allow_reuse_address = True
    with socketserver.ThreadingTCPServer(("", PORT), SituationalRoomHandler) as httpd:
        print(f"===========================================================")
        print(f"  SALA SITUACIONAL CORPOELEC / 1x10 DEL BUEN GOBIERNO")
        print(f"  SERVIDOR ACTIVO EN LA RED CORPORATIVA Y WIFI")
        print(f"===========================================================")
        print(f"  DIRECCIÓN IP DE ESTA MÁQUINA SERVIDORA: {ip_display}")
        print(f"")
        print(f"  1. PARA LAS 15 MÁQUINAS Y LAPTOPS DE LOS OPERADORES:")
        print(f"     Abre en su navegador (Chrome/Edge):")
        print(f"     --> http://{ip_display}:{PORT}/operador")
        print(f"")
        print(f"  2. PARA EL MONITOR / PANTALLA GIGANTE:")
        print(f"     --> http://{ip_display}:{PORT}/monitor")
        print(f"")
        print(f"  3. PARA TU PANTALLA DE SUPERVISOR:")
        print(f"     --> http://localhost:{PORT}/supervisor")
        print(f"===========================================================")
        print(f"  Presiona Ctrl + C en esta ventana para apagar el servidor.")
        print(f"===========================================================")
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print("\nServidor detenido por el usuario.")
