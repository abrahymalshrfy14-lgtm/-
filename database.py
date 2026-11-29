"""
طبقة قاعدة البيانات - مطابقة لـ eScalesDB.mdb الأصلية
يقرأ ويكتب في نفس الجداول والحقول:
- move (الحركات)
- cust (العملاء)
- good (البضايع)
- Users (المستخدمون)
- AppData (الإعدادات)
"""
import os
import json
import sys
from datetime import datetime

try:
    import pyodbc as _pyodbc_for_freeze
except Exception:
    _pyodbc_for_freeze = None
try:
    import sqlite3 as _sqlite3_for_freeze
except Exception:
    _sqlite3_for_freeze = None

# ===== المسارات =====
def _resolve_base():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))

BASE = _resolve_base()

def _load_config():
    cfg = {"db_path": "", "sqlite_path": "", "json_path": "", "db_fallbacks": []}
    cfg_file = ""
    cands = [os.path.join(BASE, "config.json")]
    for p in cands:
        if os.path.exists(p):
            cfg_file = p
            try:
                with open(p, encoding="utf-8") as f:
                    _d = json.load(f)
                if isinstance(_d, dict):
                    for k in cfg:
                        if k in _d and _d[k]:
                            cfg[k] = _d[k]
            except:
                pass
            break
    return cfg, cfg_file

CONFIG, CONFIG_FILE = _load_config()

def _resolve_db_path(cfg_value, default_name):
    v = str(cfg_value or "").strip()
    if not v:
        return os.path.join(BASE, default_name)
    _p = os.path.normpath(v) if os.path.isabs(v) else os.path.normpath(os.path.join(BASE, v))
    if os.path.exists(_p):
        return _p
    return os.path.join(BASE, default_name)

MDB_FILE = _resolve_db_path(CONFIG.get("db_path"), "eScalesDB.mdb")
SQLITE_FILE = _resolve_db_path(CONFIG.get("sqlite_path"), "eScalesDB_portable.sqlite")
JSON_FILE = _resolve_db_path(CONFIG.get("json_path"), "scale_data.json")

# وضع تصحيح - لتقليل المخرجات في البرنامج النهائي
DEBUG = os.environ.get("MIZAN_DEBUG", "") == "1"

def _dbg(*args):
    if DEBUG:
        print(*args)

SQLITE_MODE = [False]
MDB_OK = [False]
_DATA_CACHE = None


def _try_access_odbc():
    try:
        import pyodbc
        drivers = list(pyodbc.drivers()) if hasattr(pyodbc, 'drivers') else []
        _dbg("ODBC drivers:", drivers)
        cands = [d for d in drivers if "Access" in d or "Jet" in d or "ACE" in d]
        for d in ["Microsoft Access Driver (*.mdb, *.accdb)", "Microsoft Access Driver (*.mdb)"]:
            if d not in cands:
                cands.append(d)
        for d in cands:
            try:
                c = pyodbc.connect(r"DRIVER={%s};DBQ=%s;" % (d, MDB_FILE))
                _dbg("✅ Access متصل عبر:", d)
                SQLITE_MODE[0] = False
                MDB_OK[0] = True
                return c
            except Exception as e:
                _dbg("  - فشل", d, ":", e)
        return None
    except ImportError:
        return None


def get_conn():
    """الحصول على اتصال - Access أولاً، ثم SQLite"""
    if os.path.exists(MDB_FILE):
        c = _try_access_odbc()
        if c is not None:
            return c
        # فشل Access - استخدم SQLite إذا يحتوي بيانات
        if os.path.exists(SQLITE_FILE) and os.path.getsize(SQLITE_FILE) > 5000:
            import sqlite3
            SQLITE_MODE[0] = True
            return sqlite3.connect(SQLITE_FILE)
        # أنشئ SQLite جديد
        import sqlite3
        SQLITE_MODE[0] = True
        _create_sqlite_db()
        return sqlite3.connect(SQLITE_FILE)
    if os.path.exists(SQLITE_FILE):
        import sqlite3
        SQLITE_MODE[0] = True
        return sqlite3.connect(SQLITE_FILE)
    # أنشئ SQLite جديد
    import sqlite3
    SQLITE_MODE[0] = True
    _create_sqlite_db()
    return sqlite3.connect(SQLITE_FILE)


def _quote(name):
    """تنصيص اسم حسب نوع القاعدة"""
    if SQLITE_MODE[0]:
        return f'"{name}"'
    return f"[{name}]"


# ===== إنشاء قاعدة SQLite بديلة بنفس بنية MDB =====
def _create_sqlite_db():
    """إنشاء قاعدة SQLite بنفس بنية MDB الأصلية"""
    import sqlite3
    conn = sqlite3.connect(SQLITE_FILE)
    c = conn.cursor()

    # جدول move - مطابق لـ MDB الأصلية
    c.execute("""CREATE TABLE IF NOT EXISTS move (
        mov_id INTEGER PRIMARY KEY AUTOINCREMENT,
        cust_id INTEGER,
        goo_id INTEGER,
        CUST_NAME TEXT,
        GOO_NAME TEXT,
        DIRVE_NAME TEXT,
        car_no TEXT,
        tel_no TEXT,
        w1 REAL DEFAULT 0,
        w2 REAL DEFAULT 0,
        w3 REAL DEFAULT 0,
        mov_date TEXT,
        unit_price REAL DEFAULT 0,
        amount REAL DEFAULT 0,
        DISC_AMOUNT REAL DEFAULT 0,
        INSERTED_USER TEXT,
        UPDATED_USER TEXT,
        INSERTED_DATE TEXT,
        UPDATED_DATE TEXT,
        is_auto INTEGER DEFAULT 1,
        TY TEXT,
        status TEXT DEFAULT 'pending',
        print_count INTEGER DEFAULT 0,
        mov_year INTEGER,
        enter_date TEXT,
        stop_date TEXT,
        qty_kg REAL DEFAULT 0,
        CONT_NO TEXT,
        ref_code TEXT,
        flag INTEGER DEFAULT 0,
        flag1 INTEGER DEFAULT 0,
        flag2 INTEGER DEFAULT 0,
        flag3 INTEGER DEFAULT 0
    )""")

    # جدول cust - العملاء
    c.execute("""CREATE TABLE IF NOT EXISTS cust (
        cust_id INTEGER PRIMARY KEY AUTOINCREMENT,
        cust_name TEXT,
        CUST_ADRESS TEXT,
        CUST_NOTE TEXT,
        cust_type TEXT DEFAULT 'external',
        name_en TEXT,
        prvbalance REAL DEFAULT 0,
        tel_no TEXT
    )""")

    # جدول good - البضايع
    c.execute("""CREATE TABLE IF NOT EXISTS good (
        goo_id INTEGER PRIMARY KEY AUTOINCREMENT,
        GOO_NAME TEXT,
        GOO_NOTE TEXT,
        goo_price REAL DEFAULT 0,
        goo_tax REAL DEFAULT 0,
        goo_type TEXT,
        goo_unit TEXT DEFAULT 'طن',
        goo_unit_f TEXT,
        goo_val REAL DEFAULT 0,
        goo_calc_price REAL DEFAULT 0,
        calc_price REAL DEFAULT 0,
        max_price REAL DEFAULT 0,
        min_price REAL DEFAULT 0,
        max_disc REAL DEFAULT 0,
        is_active INTEGER DEFAULT 1,
        is_allowed_disc INTEGER DEFAULT 0,
        priceforunit REAL DEFAULT 0,
        goo_cal TEXT
    )""")

    # جدول المستخدمين
    c.execute("""CREATE TABLE IF NOT EXISTS Users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        USER_NAME TEXT,
        USER_PASSWORD TEXT,
        USER_PRIV TEXT DEFAULT 'operator',
        role TEXT DEFAULT 'operator',
        permissions TEXT
    )""")

    # جدول AppData (الإعدادات)
    c.execute("""CREATE TABLE IF NOT EXISTS AppData (k TEXT PRIMARY KEY, v TEXT)""")

    # مستخدم افتراضي
    try:
        c.execute("INSERT INTO Users (USER_NAME, USER_PASSWORD, USER_PRIV, role) VALUES ('admin', '1234', 'admin', 'admin')")
    except:
        pass

    # إعدادات افتراضية
    defaults = {
        'companyName': 'شركتي للتجارة',
        'companyLogo': '',
        'companyPhone': '',
        'companyAddress': '',
        'portName': 'COM1',
        'baudRate': '600',
        'DATA_BITS': '8',
        'PARITY': 'none',
        'STOP_BIT': '1',
        'weightMode': 'auto',
        'maxWeight': '200000',
        'ticketStartNumber': '1',
        'ticketNumberMode': 'sequential',
        'showPrintHeader': '1',
        'showPrintLogo': '1',
        'printHeaderLine1': '',
        'printHeaderLine2': '',
        'printHeaderLine3': '',
    }
    for k, v in defaults.items():
        c.execute("INSERT OR IGNORE INTO AppData (k, v) VALUES (?, ?)", (k, str(v)))

    conn.commit()
    conn.close()
    _dbg("✅ تم إنشاء قاعدة SQLite بنفس بنية MDB")


# ===== التهيئة =====
def ensure_tables():
    """التأكد من وجود الجداول، وإنشائها إذا لزم"""
    # إذا لا توجد أي قاعدة، أنشئ SQLite
    if not os.path.exists(MDB_FILE) and not os.path.exists(SQLITE_FILE) and not os.path.exists(JSON_FILE):
        _create_sqlite_db()

    try:
        conn = get_conn()
        if conn is None:
            return True
        cur = conn.cursor()

        if SQLITE_MODE[0]:
            # تأكد من وجود الجداول في SQLite
            _create_sqlite_db()
        else:
            # في Access: تحقق من الجداول وأنشئ المفقودة
            for t in ['move', 'cust', 'good']:
                try:
                    cur.execute(f"SELECT COUNT(*) FROM {t}")
                    cur.fetchone()
                    _dbg(f"✅ جدول {t} موجود")
                except:
                    _dbg(f"⚠️ جدول {t} غير موجود")

            # إنشاء جدول Users إذا لم يكن موجوداً
            try:
                cur.execute("SELECT COUNT(*) FROM Users")
                cur.fetchone()
                _dbg("✅ جدول Users موجود")
            except:
                _dbg("📋 إنشاء جدول Users...")
                try:
                    cur.execute("""CREATE TABLE Users (
                        id AUTOINCREMENT PRIMARY KEY,
                        USER_NAME TEXT(100),
                        USER_PASSWORD TEXT(100),
                        USER_PRIV TEXT(50) DEFAULT 'operator',
                        role TEXT(50) DEFAULT 'operator',
                        permissions MEMO
                    )""")
                    cur.execute("INSERT INTO Users (USER_NAME, USER_PASSWORD, USER_PRIV, role) VALUES ('admin', '1234', 'admin', 'admin')")
                    conn.commit()
                    _dbg("✅ تم إنشاء جدول Users")
                except Exception as e:
                    _dbg(f"⚠️ تعذر إنشاء Users: {e}")

            # إنشاء جدول AppData إذا لم يكن موجوداً
            try:
                cur.execute("SELECT COUNT(*) FROM AppData")
                cur.fetchone()
                _dbg("✅ جدول AppData موجود")
            except:
                _dbg("📋 إنشاء جدول AppData...")
                try:
                    cur.execute("CREATE TABLE AppData (k TEXT(100) PRIMARY KEY, v MEMO)")
                    # إعدادات افتراضية
                    defaults = {
                        'companyName': 'شركتي للتجارة',
                        'companyLogo': '',
                        'companyPhone': '',
                        'companyAddress': '',
                        'portName': 'COM1',
                        'baudRate': '600',
                        'weightMode': 'auto',
                        'maxWeight': '200000',
                        'ticketStartNumber': '1',
                        'ticketNumberMode': 'sequential',
                        'showPrintHeader': '1',
                        'showPrintLogo': '1',
                        'printHeaderLine1': '',
                        'printHeaderLine2': '',
                        'printHeaderLine3': '',
                    }
                    for k, v in defaults.items():
                        try:
                            cur.execute("INSERT INTO AppData (k, v) VALUES (?, ?)", (k, str(v)))
                        except:
                            pass
                    conn.commit()
                    _dbg("✅ تم إنشاء جدول AppData")
                except Exception as e:
                    _dbg(f"⚠️ تعذر إنشاء AppData: {e}")

        MDB_OK[0] = not SQLITE_MODE[0]
        conn.close()
        return True
    except Exception as e:
        _dbg("❌ خطأ التهيئة:", e)
        return False


# ===== قراءة البيانات =====
def _read_table(cur, table):
    """قراءة جدول كامل"""
    rows = []
    try:
        cur.execute(f"SELECT * FROM {table}")
        colnames = [c[0] for c in cur.description]
        for r in cur.fetchall():
            d = {}
            for i, cn in enumerate(colnames):
                d[cn] = r[i]
            rows.append(d)
    except Exception as e:
        _dbg(f"تحذير قراءة {table}:", e)
    return rows


def load_data():
    """تحميل كل البيانات من قاعدة MDB الأصلية"""
    global _DATA_CACHE

    # JSON احتياط
    if not os.path.exists(MDB_FILE) and not os.path.exists(SQLITE_FILE) and os.path.exists(JSON_FILE):
        try:
            with open(JSON_FILE, encoding="utf-8") as f:
                return json.load(f)
        except:
            return {}

    try:
        conn = get_conn()
        if conn is None:
            return {}
        cur = conn.cursor()

        # ===== قراءة العملاء من cust =====
        cust_rows = _read_table(cur, "cust")
        clients = []
        for c in cust_rows:
            clients.append({
                "id": str(c.get("cust_id", "")),
                "name": c.get("cust_name") or c.get("CUST_NAME") or "",
                "phone": c.get("tel_no") or "",
                "address": c.get("CUST_ADRESS") or "",
                "balance": float(c.get("prvbalance") or 0),
                "notes": c.get("CUST_NOTE") or "",
                "client_type": c.get("cust_type") or "external",
                "name_en": c.get("name_en") or "",
                "createdAt": ""
            })

        # ===== قراءة البضايع من good =====
        good_rows = _read_table(cur, "good")
        products = []
        for g in good_rows:
            products.append({
                "id": str(g.get("goo_id", "")),
                "name": g.get("GOO_NAME") or "",
                "unit": g.get("goo_unit") or "طن",
                "pricePerTon": float(g.get("goo_price") or 0),
                "pricePerBag": float(g.get("priceforunit") or 0),
                "bagWeight": 50,
                "formulaType": "per_ton",
                "customFormula": "",
                "notes": g.get("GOO_NOTE") or "",
                "code": "",
                "movementType": "both",
                "tax": float(g.get("goo_tax") or 0),
                "max_price": float(g.get("max_price") or 0),
                "min_price": float(g.get("min_price") or 0),
                "is_active": c.get("is_active", 1) if isinstance(c.get("is_active"), int) else 1
            })

        # ===== قراءة الحركات من move =====
        move_rows = _read_table(cur, "move")
        tickets = []
        for m in move_rows:
            w1 = float(m.get("w1") or m.get("W1") or 0)
            w2 = float(m.get("w2") or m.get("W2") or 0)
            w3 = float(m.get("w3") or m.get("W3") or 0)
            if w3 == 0 and w1 > 0 and w2 > 0:
                w3 = abs(w1 - w2)

            tickets.append({
                "id": "move-" + str(m.get("mov_id") or m.get("MOV_ID") or ""),
                "ticketNo": str(m.get("mov_id") or m.get("MOV_ID") or ""),
                "clientId": str(m.get("cust_id") or ""),
                "productId": str(m.get("goo_id") or ""),
                "driverId": "",
                "clientName": m.get("CUST_NAME") or "",
                "goods": m.get("GOO_NAME") or "",
                "driverName": m.get("DIRVE_NAME") or "",
                "plate": m.get("car_no") or m.get("CAR_NO") or "",
                "phone": m.get("tel_no") or m.get("TEL_NO") or "",
                "notes": "",
                "firstWeight": w1,
                "secondWeight": w2,
                "netWeight": w3,
                "bags": 0,
                "pricePerTon": float(m.get("unit_price") or 0),
                "totalAmount": float(m.get("amount") or m.get("AMOUNT") or 0),
                "direction": "in",
                "status": m.get("status") or ("completed" if w2 > 0 else "pending"),
                "createdBy": m.get("INSERTED_USER") or "",
                "editedBy": m.get("UPDATED_USER") or "",
                "entryDate": m.get("mov_date") or m.get("MOV_DATE") or "",
                "exitDate": m.get("mov_date") or "",
                "updatedAt": m.get("UPDATED_DATE") or "",
                "weightSource": "auto" if str(m.get("is_auto")) == "1" else "manual",
                "formulaType": m.get("TY") or "",
                "history": [],
                "discount": float(m.get("DISC_AMOUNT") or 0),
                "qty_kg": float(m.get("qty_kg") or 0),
                "print_count": int(m.get("print_count") or 0),
                "ref_code": m.get("ref_code") or "",
                "CONT_NO": m.get("CONT_NO") or ""
            })

        # ===== قراءة المستخدمين =====
        users = []
        try:
            user_rows = _read_table(cur, "Users")
            seen_usernames = set()
            for u in user_rows:
                un = u.get("USER_NAME") or u.get("username") or ""
                # Skip duplicates by username
                if un and un in seen_usernames:
                    continue
                if un:
                    seen_usernames.add(un)
                perms = {}
                try:
                    perms = json.loads(u.get("permissions") or "{}")
                except:
                    pass
                users.append({
                    "id": str(u.get("id") or ""),
                    "username": un,
                    "password": u.get("USER_PASSWORD") or u.get("password") or "",
                    "role": u.get("role") or u.get("USER_PRIV") or "operator",
                    "permissions": perms
                })
        except:
            users = [{"id": "1", "username": "admin", "password": "1234", "role": "admin", "permissions": {}}]

        # إذا لم يوجد أي مستخدم، أضف الأدمن الافتراضي
        if not users:
            users = [{"id": "1", "username": "admin", "password": "1234", "role": "admin", "permissions": {}}]
        # تأكد من وجود أدمن
        if not any(u.get("username") == "admin" for u in users):
            users.insert(0, {"id": "1", "username": "admin", "password": "1234", "role": "admin", "permissions": {}})

        # ===== الإعدادات من AppData =====
        settings = {}
        try:
            cur.execute("SELECT k, v FROM AppData")
            for k, v in cur.fetchall():
                settings[k] = v
        except:
            pass

        # إعدادات افتراضية إذا لم تكن موجودة
        defaults = {
            'companyName': 'شركتي للتجارة',
            'portName': 'COM1',
            'baudRate': '600',
            'weightMode': 'auto',
            'maxWeight': '200000',
            'ticketStartNumber': '1',
            'ticketNumberMode': 'sequential',
            'showPrintHeader': True,
            'showPrintLogo': True,
        }
        for k, v in defaults.items():
            if k not in settings:
                settings[k] = v

        conn.close()

        data = {
            "clients": clients,
            "products": products,
            "drivers": [],
            "tickets": tickets,
            "users": users,
            "settings": settings,
            "currentUser": "admin",
            "draft": None
        }
        _DATA_CACHE = data
        return data
    except Exception as e:
        _dbg("❌ فشل تحميل البيانات:", e)
        # JSON احتياط
        if os.path.exists(JSON_FILE):
            try:
                with open(JSON_FILE, encoding="utf-8") as f:
                    return json.load(f)
            except:
                pass
        return {"clients": [], "products": [], "drivers": [], "tickets": [], "users": [], "settings": {}, "currentUser": "admin", "draft": None}


# ===== حفظ البيانات =====
def save_data(data):
    """حفظ البيانات في نفس جداول MDB الأصلية"""
    global _DATA_CACHE
    _DATA_CACHE = None

    # JSON احتياط
    if not os.path.exists(MDB_FILE) and not os.path.exists(SQLITE_FILE) and os.path.exists(JSON_FILE):
        try:
            with open(JSON_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except:
            pass
        return True

    try:
        conn = get_conn()
        if conn is None:
            return False
        cur = conn.cursor()

        # ===== حفظ العملاء في cust =====
        # نحتفظ بتعيين بين معرف الواجهة (نصي) ومعرف Access (رقمي)
        # لتجنب إنشاء سجلات مكررة عند اختلاف نوع المعرف
        try:
            cur.execute("SELECT cust_id, cust_name FROM cust")
            existing_rows = cur.fetchall()
            existing_cust = {str(r[0]) for r in existing_rows}
            # خريطة الاسم -> cust_id (لتحديد العميل الموجود بالاسم)
            name_to_id = {}
            for r in existing_rows:
                cid = r[0]
                cname = r[1] if len(r) > 1 else None
                if cname and cname not in name_to_id:
                    name_to_id[cname] = cid
        except:
            existing_cust = set()
            name_to_id = {}

        for c in data.get("clients", []):
            cid = str(c.get("id", ""))
            cname = c.get("name", "")
            vals = (
                c.get("name", ""),
                c.get("phone", ""),
                c.get("address", ""),
                c.get("notes", ""),
                c.get("client_type", "external"),
                float(c.get("balance") or 0),
                c.get("name_en", "")
            )
            try:
                # تحديد ما إذا كان موجوداً: بالمعرف أو بالاسم
                update_id = None
                if cid in existing_cust and cid:
                    update_id = cid
                elif cname and cname in name_to_id:
                    # العميل موجود بالاسم - حدّثه
                    update_id = str(name_to_id[cname])
                
                if update_id:
                    try:
                        uid_int = int(update_id)
                        cur.execute("""UPDATE cust SET cust_name=?, tel_no=?, CUST_ADRESS=?, CUST_NOTE=?, cust_type=?, prvbalance=?, name_en=? 
                            WHERE cust_id=?""", vals + (uid_int,))
                    except:
                        cur.execute("""UPDATE cust SET cust_name=?, tel_no=?, CUST_ADRESS=?, CUST_NOTE=?, cust_type=?, prvbalance=?, name_en=? 
                            WHERE cust_id=?""", vals + (update_id,))
                else:
                    # عميل جديد - أدخل بمعرف Access AutoNumber
                    cur.execute("""INSERT INTO cust (cust_name, tel_no, CUST_ADRESS, CUST_NOTE, cust_type, prvbalance, name_en)
                        VALUES (?,?,?,?,?,?,?)""", vals)
                    # تحديث الخرائط
                    try:
                        cur.execute("SELECT @@IDENTITY")
                        new_id = cur.fetchone()[0]
                        if new_id:
                            existing_cust.add(str(new_id))
                            if cname:
                                name_to_id[cname] = new_id
                    except:
                        pass
            except Exception as e:
                _dbg("خطأ حفظ عميل:", e)

        # ===== حفظ البضايع في good =====
        # نفس منطق العملاء - تعيين بالاسم لتفادي التكرار
        try:
            cur.execute("SELECT goo_id, GOO_NAME FROM good")
            good_rows = cur.fetchall()
            existing_good = {str(r[0]) for r in good_rows}
            gname_to_id = {}
            for r in good_rows:
                gid = r[0]
                gname = r[1] if len(r) > 1 else None
                if gname and gname not in gname_to_id:
                    gname_to_id[gname] = gid
        except:
            existing_good = set()
            gname_to_id = {}

        for p in data.get("products", []):
            pid = str(p.get("id", ""))
            pname = p.get("name", "")
            vals = (
                p.get("name", ""),
                p.get("notes", ""),
                float(p.get("pricePerTon") or 0),
                p.get("unit", "طن"),
                float(p.get("tax") or 0),
                p.get("movementType", "both"),
                float(p.get("pricePerBag") or 0)
            )
            try:
                update_pid = None
                if pid in existing_good and pid:
                    update_pid = pid
                elif pname and pname in gname_to_id:
                    update_pid = str(gname_to_id[pname])
                
                if update_pid:
                    try:
                        uid_int = int(update_pid)
                        cur.execute("""UPDATE good SET GOO_NAME=?, GOO_NOTE=?, goo_price=?, goo_unit=?, goo_tax=?, goo_type=?, priceforunit=? 
                            WHERE goo_id=?""", vals + (uid_int,))
                    except:
                        cur.execute("""UPDATE good SET GOO_NAME=?, GOO_NOTE=?, goo_price=?, goo_unit=?, goo_tax=?, goo_type=?, priceforunit=? 
                            WHERE goo_id=?""", vals + (update_pid,))
                else:
                    cur.execute("""INSERT INTO good (GOO_NAME, GOO_NOTE, goo_price, goo_unit, goo_tax, goo_type, priceforunit)
                        VALUES (?,?,?,?,?,?,?)""", vals)
                    try:
                        cur.execute("SELECT @@IDENTITY")
                        new_id = cur.fetchone()[0]
                        if new_id:
                            existing_good.add(str(new_id))
                            if pname:
                                gname_to_id[pname] = new_id
                    except:
                        pass
            except Exception as e:
                _dbg("خطأ حفظ بضاعة:", e)

        # ===== حفظ الحركات في move =====
        try:
            cur.execute("SELECT mov_id FROM move")
            existing_move = {str(r[0]) for r in cur.fetchall()}
        except:
            existing_move = set()

        for t in data.get("tickets", []):
            # استخراج mov_id من id (إذا كان "move-123" نأخذ 123)
            tid = str(t.get("id", ""))
            mov_id = tid.replace("move-", "") if tid.startswith("move-") else tid

            w1 = float(t.get("firstWeight") or 0)
            w2 = float(t.get("secondWeight") or 0)
            w3 = float(t.get("netWeight") or 0)
            if w3 == 0 and w1 > 0 and w2 > 0:
                w3 = abs(w1 - w2)

            vals = (
                t.get("clientName", ""),
                t.get("goods", ""),
                t.get("driverName", ""),
                t.get("plate", ""),
                t.get("phone", ""),
                w1, w2, w3,
                t.get("entryDate", ""),
                float(t.get("pricePerTon") or 0),
                float(t.get("totalAmount") or 0),
                t.get("createdBy", ""),
                t.get("editedBy", ""),
                1 if t.get("weightSource") == "auto" else 0,
                t.get("status", "pending"),
                t.get("direction", "in"),
                int(t.get("print_count") or 0)
            )

            try:
                if mov_id in existing_move and mov_id:
                    cur.execute("""UPDATE move SET CUST_NAME=?, GOO_NAME=?, DIRVE_NAME=?, car_no=?, tel_no=?,
                        w1=?, w2=?, w3=?, mov_date=?, unit_price=?, amount=?, 
                        INSERTED_USER=?, UPDATED_USER=?, is_auto=?, status=?, TY=?, print_count=?
                        WHERE mov_id=?""", vals + (mov_id,))
                else:
                    # إدخال جديد
                    try:
                        mid_int = int(mov_id)
                        cur.execute("""INSERT INTO move (mov_id, CUST_NAME, GOO_NAME, DIRVE_NAME, car_no, tel_no,
                            w1, w2, w3, mov_date, unit_price, amount, 
                            INSERTED_USER, UPDATED_USER, is_auto, status, TY, print_count)
                            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", (mid_int,) + vals)
                    except:
                        cur.execute("""INSERT INTO move (CUST_NAME, GOO_NAME, DIRVE_NAME, car_no, tel_no,
                            w1, w2, w3, mov_date, unit_price, amount, 
                            INSERTED_USER, UPDATED_USER, is_auto, status, TY, print_count)
                            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", vals)
            except Exception as e:
                _dbg("خطأ حفظ حركة:", e)

        # ===== حفظ الإعدادات في AppData =====
        try:
            for k, v in (data.get("settings") or {}).items():
                v_str = str(v) if not isinstance(v, str) else v
                if SQLITE_MODE[0]:
                    cur.execute("INSERT OR REPLACE INTO AppData (k, v) VALUES (?, ?)", (k, v_str))
                else:
                    cur.execute("DELETE FROM AppData WHERE k=?", (k,))
                    cur.execute("INSERT INTO AppData (k, v) VALUES (?, ?)", (k, v_str))
        except Exception as e:
            _dbg("خطأ حفظ الإعدادات:", e)

        # ===== حفظ المستخدمين في Users =====
        # نحدث الموجود ونضيف الجديد، بدون حذف القديم
        try:
            try:
                cur.execute("SELECT id FROM Users")
                existing_users = {str(r[0]) for r in cur.fetchall()}
            except:
                existing_users = set()

            for u in (data.get("users") or []):
                uid = str(u.get("id", ""))
                if not uid:
                    continue
                un = u.get("username", "")
                pw = u.get("password", "")
                role = u.get("role", "operator")
                perms = u.get("permissions", {})
                if not isinstance(perms, str):
                    perms = json.dumps(perms, ensure_ascii=False)
                try:
                    if uid in existing_users:
                        cur.execute("UPDATE Users SET USER_NAME=?, USER_PASSWORD=?, role=?, permissions=? WHERE id=?",
                                    (un, pw, role, perms, uid))
                    else:
                        try:
                            uid_int = int(uid)
                            cur.execute("INSERT INTO Users (id, USER_NAME, USER_PASSWORD, role, permissions) VALUES (?,?,?,?,?)",
                                        (uid_int, un, pw, role, perms))
                        except:
                            cur.execute("INSERT INTO Users (USER_NAME, USER_PASSWORD, role, permissions) VALUES (?,?,?,?)",
                                        (un, pw, role, perms))
                except Exception as e:
                    _dbg("خطأ حفظ مستخدم:", e)
        except Exception as e:
            _dbg("خطأ حفظ المستخدمين:", e)

        conn.commit()
        conn.close()
        _dbg("✅ تم حفظ البيانات في قاعدة MDB")

        # احتياط JSON
        try:
            with open(JSON_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except:
            pass
        return True
    except Exception as e:
        _dbg("❌ فشل الحفظ:", e)
        try:
            with open(JSON_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except:
            pass
        return False


# ===== تصدير MDB إلى SQLite =====
def export_mdb_to_sqlite():
    """تصدير من Access إلى SQLite"""
    import sqlite3
    _dbg("📦 تصدير MDB -> SQLite...")

    if not os.path.exists(MDB_FILE):
        return {"ok": False, "error": "ملف Access غير موجود"}

    conn = get_conn()
    if SQLITE_MODE[0]:
        return {"ok": False, "error": "النظام يعمل على SQLite أصلاً"}

    cur = conn.cursor()

    if os.path.exists(SQLITE_FILE):
        import shutil
        shutil.copyfile(SQLITE_FILE, SQLITE_FILE + ".bak")

    _create_sqlite_db()
    lite = sqlite3.connect(SQLITE_FILE)
    lc = lite.cursor()

    tables = ["move", "cust", "good", "Users", "AppData"]
    total = 0
    for t in tables:
        try:
            cur.execute(f"SELECT * FROM {t}")
            cols = [c[0] for c in cur.description]
            rows = cur.fetchall()
            if not rows:
                continue
            lc.execute(f"DELETE FROM {t}")
            ph = ",".join(["?"] * len(cols))
            cn = ",".join([f'"{c}"' for c in cols])
            for r in rows:
                vals = [v if v is not None else "" for v in r]
                lc.execute(f'INSERT INTO {t} ({cn}) VALUES ({ph})', vals)
            lite.commit()
            total += len(rows)
            _dbg(f"  ✅ {t}: {len(rows)} سجل")
        except Exception as e:
            _dbg(f"  ⚠️ {t}: {e}")

    lite.close()
    conn.close()
    return {"ok": True, "exported": total, "sqlite_path": SQLITE_FILE}


# ===== معلومات قاعدة البيانات =====
def get_db_info():
    """معلومات قاعدة البيانات"""
    def _fi(p):
        try:
            return {"exists": os.path.exists(p), "size": os.path.getsize(p) if os.path.exists(p) else 0,
                    "size_h": _fmt_size(os.path.getsize(p)) if os.path.exists(p) else "0 B"}
        except:
            return {"exists": False, "size": 0, "size_h": "0 B"}

    mode = "Access (MDB)" if MDB_OK[0] else ("SQLite" if SQLITE_MODE[0] else "JSON")
    return {
        "ok": True, "base": BASE, "mdb_file": MDB_FILE, "mode": mode,
        "mdb": _fi(MDB_FILE), "sqlite": _fi(SQLITE_FILE), "json": _fi(JSON_FILE)
    }


def _fmt_size(n):
    try:
        n = float(n)
        for u in ["B", "KB", "MB", "GB"]:
            if n < 1024:
                return f"{n:.1f} {u}"
            n /= 1024
        return f"{n:.1f} TB"
    except:
        return str(n)


# ===== النسخ الاحتياطي والاسترجاع =====
BACKUP_DIR = os.path.join(BASE, "backups")


def do_backup():
    """نسخة احتياطية ZIP"""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
    _n = 0
    while os.path.exists(os.path.join(BACKUP_DIR, f"backup_{ts}.zip")):
        _n += 1
        ts = datetime.now().strftime('%Y-%m-%d_%H-%M-%S') + f"_{_n}"
    name = f"backup_{ts}.zip"
    path = os.path.join(BACKUP_DIR, name)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for f in [MDB_FILE, SQLITE_FILE, JSON_FILE]:
            if f and os.path.exists(f):
                try:
                    z.write(f, os.path.basename(f))
                except:
                    pass
    # الاحتفاظ بآخر 30 نسخة
    try:
        allb = sorted([os.path.join(BACKUP_DIR, x) for x in os.listdir(BACKUP_DIR) if x.endswith(".zip")],
                       key=lambda x: os.path.getmtime(x))
        for old in allb[:-30]:
            try:
                os.remove(old)
            except:
                pass
    except:
        pass
    return {"ok": True, "file": name, "path": path, "size": os.path.getsize(path),
            "size_h": _fmt_size(os.path.getsize(path)), "folder": BACKUP_DIR}


def list_backups():
    """قائمة النسخ الاحتياطية"""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    out = []
    for fn in sorted(os.listdir(BACKUP_DIR), reverse=True):
        if not fn.endswith(".zip"):
            continue
        fp = os.path.join(BACKUP_DIR, fn)
        try:
            mt = datetime.fromtimestamp(os.path.getmtime(fp)).strftime('%Y-%m-%d %H:%M:%S')
            out.append({"name": fn, "size": os.path.getsize(fp),
                        "size_h": _fmt_size(os.path.getsize(fp)), "modified": mt})
        except:
            pass
    out.sort(key=lambda x: x["modified"], reverse=True)
    return {"ok": True, "backups": out, "folder": BACKUP_DIR}


def do_restore_zip(zip_path):
    """استرجاع نسخة احتياطية"""
    try:
        do_backup()  # نسخة احتياطية قبل الاسترجاع
    except:
        pass
    with zipfile.ZipFile(zip_path, "r") as z:
        _tmpdir = os.path.join(BASE, "_restore_tmp")
        import shutil as _sh
        if os.path.exists(_tmpdir):
            _sh.rmtree(_tmpdir)
        os.makedirs(_tmpdir)
        z.extractall(_tmpdir)
        _map = {
            "eScalesDB.mdb": MDB_FILE,
            "eScalesDB_portable.sqlite": SQLITE_FILE,
            "scale_data.json": JSON_FILE,
            "mizan.mdb": MDB_FILE,
            "mizan.db": SQLITE_FILE,
        }
        _found = []
        for _root, _dirs, _files in os.walk(_tmpdir):
            for _fn in _files:
                if _fn in _map:
                    _sh.copyfile(os.path.join(_root, _fn), _map[_fn])
                    _found.append(_fn)
        _sh.rmtree(_tmpdir, ignore_errors=True)
        if not _found:
            raise ValueError("الـ ZIP لا يحتوي على ملف قاعدة معروف")
    # إعادة فحص القاعدة
    global _DATA_CACHE
    _DATA_CACHE = None
    ensure_tables()
    return {"ok": True}


import zipfile
