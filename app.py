#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
LabNote  ·  本地实验工作台  v0.8.0 · 课题组版
======================================================
核心功能仅依赖 Python 标准库：python app.py 即可运行；可选 OCR 需另行安装。
结构化数据默认保存在本机 data/lab.db，附件与配置位于 data 目录；不强制上传第三方云存储。
在线 AI、SMTP、隧道和外部备份等可选功能会按实际配置传输必要数据。

  python app.py                            # 启动，默认 0.0.0.0:8765
  python app.py --reset                    # 清空并重新灌入演示数据（保留账号）
  python app.py --demo                     # 灌入多角色演示数据（1 导师 + 3 学生 + 若干课题）
  python app.py --reset-password <登录名>   # 重设某个账号的密码

模型：
  课题 → 模块（并行） → 目标（里程碑） → 实验类别 → 单次实验 → 步骤
  进度只由「目标达成」推进；单次实验做得再多、失败多少次，都不算推进。

角色（课题组版）：
  导师 pi   下发课题 / 看全组框架总览 / 管成员；看不到任何实验与步骤明细，不能改学生数据
  学生      只能读写 owner_id 是自己的课题，看不到其他学生的课题（接口层过滤）
"""

import argparse
import base64
import binascii
import ctypes
import getpass
import hashlib
import hmac
import ipaddress
import json
import os
import re
import secrets
import socket
import sqlite3
import time

try:                      # 组会 PPT 生成器（纯标准库）
    import pptxgen
except Exception:         # 文件丢了也不该让整个服务起不来
    pptxgen = None
import sys
import urllib.error
import urllib.parse
import urllib.request
import uuid
from datetime import date, datetime, timedelta
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs

try:
    import docparse
except Exception:                      # 少一个文件也不该让整个服务起不来
    docparse = None

BASE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE, "data")
STATIC_DIR = os.path.join(BASE, "static")
# 数据库路径：默认仍是 data/lab.db；本地测试/多副本部署可用环境变量 LABNOTE_DB 覆盖。
DB_PATH = os.environ.get("LABNOTE_DB") or os.path.join(DATA_DIR, "lab.db")
# 图片/附件放数据库旁边（测试库在 .run/ 时就落在 .run/media，不污染 data/）
MEDIA_DIR = os.path.join(os.path.dirname(os.path.abspath(DB_PATH)), "media")
MEDIA_MAX_BYTES = 8 * 1024 * 1024
# 请求体上限：匿名端点先收紧，认证后的上传再放宽；任何路径都不再无限读取。
ANON_BODY_BYTES = 256 * 1024
MAX_BODY_BYTES = 96 * 1024 * 1024

# ---- 敏感配置：Windows 用 DPAPI 加密；其他平台退回文件权限 ----
_SECRET_PREFIX = "dpapi:"
_SECRET_WARNED = False
DEBUG_CODES = os.environ.get("LABNOTE_DEBUG_CODES") == "1"
DEMO_MODE = os.environ.get("LABNOTE_DEMO_MODE") == "1" or "--demo" in sys.argv
SETUP_TOKEN = (os.environ.get("LABNOTE_SETUP_TOKEN") or "").strip()
PRIVACY_VERSION = "2026-12-07"
TERMS_VERSION = "2026-12-07"
AI_NOTICE_VERSION = "2026-12-07"
APP_VERSION = "0.8.0"
UPDATE_INFO_URL = "https://cdn.jsdelivr.net/gh/Crazycumin/LabNote@main/version.json"


class BodyTooLarge(Exception):
    pass


def _secret_warn(msg):
    global _SECRET_WARNED
    if not _SECRET_WARNED:
        _SECRET_WARNED = True
        print("  ! 密钥保护降级：" + msg, file=sys.stderr, flush=True)


def _dpapi(data, protect=True):
    """Windows DPAPI：密钥只能被当前 Windows 用户解开。"""
    if os.name != "nt":
        raise OSError("DPAPI only on Windows")

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", ctypes.c_ulong),
                    ("pbData", ctypes.POINTER(ctypes.c_char))]

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    blob_in = DATA_BLOB(len(data), ctypes.cast(ctypes.create_string_buffer(data, len(data)),
                                               ctypes.POINTER(ctypes.c_char)))
    blob_out = DATA_BLOB()
    if protect:
        crypt32.CryptProtectData.argtypes = [
            ctypes.POINTER(DATA_BLOB), ctypes.c_wchar_p, ctypes.POINTER(DATA_BLOB),
            ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong, ctypes.POINTER(DATA_BLOB)]
        ok = crypt32.CryptProtectData(ctypes.byref(blob_in), "LabNote", None,
                                      None, None, 0x1, ctypes.byref(blob_out))
    else:
        crypt32.CryptUnprotectData.argtypes = [
            ctypes.POINTER(DATA_BLOB), ctypes.POINTER(ctypes.c_wchar_p), ctypes.POINTER(DATA_BLOB),
            ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong, ctypes.POINTER(DATA_BLOB)]
        ok = crypt32.CryptUnprotectData(ctypes.byref(blob_in), None, None,
                                        None, None, 0x1, ctypes.byref(blob_out))
    if not ok:
        raise OSError("DPAPI failed")
    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        kernel32.LocalFree(blob_out.pbData)


def encrypt_secret(value):
    value = (value or "").strip()
    if not value or value.startswith(_SECRET_PREFIX):
        return value
    if os.name == "nt":
        try:
            return _SECRET_PREFIX + base64.b64encode(_dpapi(value.encode("utf-8"), True)).decode("ascii")
        except Exception as e:
            _secret_warn("DPAPI 加密失败，暂存明文（%s）" % str(e)[:80])
    return value


def decrypt_secret(value):
    value = (value or "").strip()
    if not value.startswith(_SECRET_PREFIX):
        return value
    if os.name != "nt":
        _secret_warn("非 Windows 环境无法解开 DPAPI 密文")
        return ""
    try:
        raw = base64.b64decode(value[len(_SECRET_PREFIX):].encode("ascii"))
        return _dpapi(raw, False).decode("utf-8", "replace")
    except Exception as e:
        _secret_warn("DPAPI 解密失败（%s）" % str(e)[:80])
        return ""


def secure_file(path):
    if os.name == "nt":
        return
    try:
        if os.path.exists(path):
            os.chmod(path, 0o600)
    except OSError:
        pass

# --------------------------------------------------------------------------
# 数据库
# --------------------------------------------------------------------------

SCHEMA = """
CREATE TABLE IF NOT EXISTS projects(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL, code TEXT DEFAULT '', desc TEXT DEFAULT '',
  created TEXT DEFAULT (datetime('now','localtime')),
  owner_id INTEGER DEFAULT 0, assigned_by INTEGER DEFAULT 0,
  assigned_at TEXT DEFAULT '', origin_id TEXT DEFAULT '', updated_at TEXT DEFAULT ''
);
CREATE TABLE IF NOT EXISTS phases(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  project_id INTEGER NOT NULL, name TEXT NOT NULL,
  seq INTEGER DEFAULT 0, desc TEXT DEFAULT ''
);
CREATE TABLE IF NOT EXISTS goals(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  phase_id INTEGER NOT NULL, name TEXT NOT NULL,
  seq INTEGER DEFAULT 0, status TEXT DEFAULT 'planned',
  done_date TEXT DEFAULT '', note TEXT DEFAULT ''
);
CREATE TABLE IF NOT EXISTS experiments(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  phase_id INTEGER NOT NULL, goal_id INTEGER DEFAULT 0,
  name TEXT NOT NULL, status TEXT DEFAULT 'planned', planned_date TEXT DEFAULT '',
  notes TEXT DEFAULT '', template_id INTEGER DEFAULT 0, template_name TEXT DEFAULT '',
  category TEXT DEFAULT '', sort INTEGER DEFAULT 0,
  created TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS steps(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  experiment_id INTEGER NOT NULL, seq INTEGER DEFAULT 0,
  text TEXT NOT NULL, params TEXT DEFAULT '{}',
  status TEXT DEFAULT 'todo', result TEXT DEFAULT ''
);
CREATE TABLE IF NOT EXISTS media(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  experiment_id INTEGER NOT NULL,
  kind TEXT DEFAULT 'photo',
  file TEXT NOT NULL, thumb TEXT DEFAULT '',
  w INTEGER DEFAULT 0, h INTEGER DEFAULT 0, bytes INTEGER DEFAULT 0,
  caption TEXT DEFAULT '', created TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS manuals(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  title TEXT NOT NULL, brand TEXT DEFAULT '', category TEXT DEFAULT '',
  kind TEXT DEFAULT 'pdf', ext TEXT DEFAULT '', file TEXT DEFAULT '',
  text TEXT DEFAULT '', chars INTEGER DEFAULT 0, pages INTEGER DEFAULT 0,
  size INTEGER DEFAULT 0, uploaded_by INTEGER DEFAULT 0, scope_id INTEGER DEFAULT 0,
  ai_json TEXT DEFAULT '', ai_at TEXT DEFAULT '',
  tr_json TEXT DEFAULT '', tr_at TEXT DEFAULT '',
  created TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS manual_sections(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  manual_id INTEGER NOT NULL, idx INTEGER DEFAULT 0,
  heading TEXT DEFAULT '', body TEXT DEFAULT ''
);
CREATE TABLE IF NOT EXISTS manual_pages(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  manual_id INTEGER NOT NULL, idx INTEGER DEFAULT 0,
  file TEXT NOT NULL, w INTEGER DEFAULT 0, h INTEGER DEFAULT 0
);
CREATE TABLE IF NOT EXISTS tags(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL,
  kind TEXT DEFAULT 'other',
  color TEXT DEFAULT '',
  aliases TEXT DEFAULT '[]',
  scope_id INTEGER DEFAULT 0,
  created TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS experiment_tags(
  experiment_id INTEGER NOT NULL,
  tag_id INTEGER NOT NULL,
  UNIQUE(experiment_id, tag_id)
);
CREATE TABLE IF NOT EXISTS templates(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL, category TEXT DEFAULT '', desc TEXT DEFAULT '',
  uses INTEGER DEFAULT 0, last_used TEXT DEFAULT '', source TEXT DEFAULT 'builtin',
  scope_id INTEGER DEFAULT 0,
  created TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS template_steps(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  template_id INTEGER NOT NULL, seq INTEGER DEFAULT 0,
  text TEXT NOT NULL, params TEXT DEFAULT '{}'
);
CREATE TABLE IF NOT EXISTS users(
  id       INTEGER PRIMARY KEY AUTOINCREMENT,
  username TEXT NOT NULL UNIQUE,
  name     TEXT NOT NULL,
  role     TEXT NOT NULL DEFAULT 'student',
  pwd_hash TEXT NOT NULL,
  salt     TEXT NOT NULL,
  active   INTEGER NOT NULL DEFAULT 1,
  is_owner INTEGER NOT NULL DEFAULT 0,
  email    TEXT DEFAULT '',
  email_verified_at TEXT DEFAULT '',
  terms_version TEXT DEFAULT '',
  terms_at TEXT DEFAULT '',
  age_confirmed INTEGER NOT NULL DEFAULT 0,
  consent_version TEXT DEFAULT '',
  consent_at      TEXT DEFAULT '',
  created  TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS sessions(
  token   TEXT PRIMARY KEY,
  user_id INTEGER NOT NULL,
  created TEXT DEFAULT (datetime('now','localtime')),
  expires TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS invites(
  code       TEXT PRIMARY KEY,
  created_by INTEGER NOT NULL,
  created    TEXT DEFAULT (datetime('now','localtime')),
  expires    TEXT NOT NULL,
  used_by    INTEGER DEFAULT 0,
  used_at    TEXT DEFAULT '',
  revoked    INTEGER DEFAULT 0
);
"""

def db():
    # timeout：并发写时等锁，而不是立刻抛 "database is locked"
    con = sqlite3.connect(DB_PATH, timeout=15)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA busy_timeout=15000")
    return con

def rows(con, sql, args=()):
    return [dict(r) for r in con.execute(sql, args).fetchall()]

def one(con, sql, args=()):
    r = con.execute(sql, args).fetchone()
    return dict(r) if r else None

def insert(con, sql, args=()):
    cur = con.execute(sql, args)
    con.commit()
    return cur.lastrowid

def run(con, sql, args=()):
    con.execute(sql, args)
    con.commit()

def load_params(s):
    if not s:
        return {}
    try:
        v = json.loads(s)
        if isinstance(v, dict):
            return v
        return {"备注": str(v)}
    except Exception:
        return {"备注": s} if str(s).strip() else {}

def dump_params(p):
    if isinstance(p, str):
        return json.dumps(load_params(p), ensure_ascii=False)
    if not p:
        return "{}"
    return json.dumps({str(k): str(v) for k, v in p.items()}, ensure_ascii=False)

def param_text(p):
    return " · ".join(f"{k} {v}" for k, v in p.items() if str(v).strip())

# --------------------------------------------------------------------------
# 账号 / 会话 / 权限
# --------------------------------------------------------------------------
# 密码：PBKDF2-HMAC-SHA256，120000 轮，salt 16 字节（hex 存）。绝不存明文、不写日志。
# 会话：secrets.token_urlsafe(32) 存 sessions 表，cookie 名 sid，HttpOnly + SameSite=Lax，30 天。

PBKDF2_ITER = 120000
SESSION_DAYS = 30
COOKIE_NAME = "sid"
ANON_PATHS = ("/api/login", "/api/register", "/api/auth/email-code", "/api/register/email")
USERNAME_RE = re.compile(r"^[A-Za-z0-9_.-]{2,24}$")

def now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def hash_pwd(pwd, salt_hex):
    return hashlib.pbkdf2_hmac("sha256", pwd.encode("utf-8"),
                               bytes.fromhex(salt_hex), PBKDF2_ITER).hex()

def make_password(pwd):
    salt = secrets.token_bytes(16).hex()
    return salt, hash_pwd(pwd, salt)

# 登录失败分支也跑一次同等成本的 PBKDF2，避免用响应时间枚举账号。
_DUMMY_SALT = "00" * 16
_DUMMY_HASH = hash_pwd("labnote-dummy", _DUMMY_SALT)

def validate_username(s):
    if not (s or "").strip():
        return "登录名不能为空"
    if not USERNAME_RE.match(s):
        return "登录名用 2–24 位字母、数字或 _ . -"
    return ""

def validate_password(s):
    if len(s or "") < 6:
        return "密码至少 6 位"
    return ""

# --------------------------------------------------------------------------
# 限流 / 邮箱验证码 / 审计（自助注册用）
# --------------------------------------------------------------------------

EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+\-]{1,64}@[A-Za-z0-9.\-]+\.[A-Za-z]{2,12}$")
CODE_TTL_MIN = 10           # 验证码 10 分钟有效
CODE_MAX_TRIES = 5          # 错 5 次作废
_RL = {}                    # 内存限流：key -> [时间戳]


def rate_ok(key, limit, window):
    """滑动窗口限流。返回 (是否允许, 还要等几秒)。"""
    now = time.time()
    arr = [t for t in _RL.get(key, []) if now - t < window]
    if len(arr) >= limit:
        _RL[key] = arr
        return False, int(window - (now - arr[0])) + 1
    arr.append(now)
    _RL[key] = arr
    # 顺手清掉过期 key，防止内存越用越多
    if len(_RL) > 5000:
        for k in [k for k, v in list(_RL.items()) if not v or now - v[-1] > 3600]:
            _RL.pop(k, None)
    return True, 0


def code_hash(email, code):
    return hashlib.sha256(("labnote:%s:%s" % (email.lower(), code)).encode("utf-8")).hexdigest()


def save_account_code(con, email, purpose, user_id=0, ip=""):
    """生成并保存“账号类”验证码（邮箱验证/找回密码），返回 6 位明文。"""
    code = "%06d" % secrets.randbelow(1000000)
    exp = (datetime.now() + timedelta(minutes=CODE_TTL_MIN)).strftime("%Y-%m-%d %H:%M:%S")
    run(con, "INSERT INTO account_codes(email,purpose,user_id,code_hash,expires,tries,sent_at,ip) "
             "VALUES(?,?,?,?,?,0,?,?) "
             "ON CONFLICT(email,purpose) DO UPDATE SET user_id=excluded.user_id,"
             " code_hash=excluded.code_hash, expires=excluded.expires, tries=0,"
             " sent_at=excluded.sent_at, ip=excluded.ip",
        (normalize_email(email), purpose, int(user_id or 0), code_hash(email, code), exp,
         now_str(), ip or ""))
    return code


def check_account_code(con, email, purpose, code, consume=False):
    """返回 (ok, error)。consume=True 时成功后删除验证码。"""
    email = normalize_email(email)
    row = one(con, "SELECT * FROM account_codes WHERE email=? AND purpose=?", (email, purpose))
    if not row or (row["expires"] or "") < now_str():
        return False, "验证码已过期，请重新获取"
    if int(row["tries"] or 0) >= CODE_MAX_TRIES:
        run(con, "DELETE FROM account_codes WHERE email=? AND purpose=?", (email, purpose))
        return False, "验证码错误次数过多，请重新获取"
    if not hmac.compare_digest(row["code_hash"], code_hash(email, code)):
        run(con, "UPDATE account_codes SET tries=tries+1 WHERE email=? AND purpose=?", (email, purpose))
        left = CODE_MAX_TRIES - int(row["tries"] or 0) - 1
        return False, "验证码不正确，还可尝试 %d 次" % max(left, 0)
    if consume:
        run(con, "DELETE FROM account_codes WHERE email=? AND purpose=?", (email, purpose))
    return True, ""


def send_mail(cfg, to, subject, body):
    """用配置的 SMTP 发一封纯文本邮件。没配置就抛异常，由调用方走调试模式。"""
    host = (cfg.get("smtp_host") or "").strip()
    user = (cfg.get("smtp_user") or "").strip()
    pwd = (cfg.get("smtp_pass") or "").strip()
    sender = (cfg.get("smtp_from") or user).strip()
    if not (host and user and pwd):
        raise RuntimeError("没配置发件邮箱")
    try:
        port = int(cfg.get("smtp_port") or 465)
    except (TypeError, ValueError):
        port = 465
    import smtplib
    from email.header import Header
    from email.mime.text import MIMEText
    from email.utils import formataddr
    msg = MIMEText(body, "plain", "utf-8")
    msg["Subject"] = Header(subject, "utf-8")
    msg["From"] = formataddr((str(Header("LabNote", "utf-8")), sender))
    msg["To"] = to
    if port == 465:
        srv = smtplib.SMTP_SSL(host, port, timeout=20)
    else:
        srv = smtplib.SMTP(host, port, timeout=20)
        srv.ehlo()
        try:
            srv.starttls()
        except smtplib.SMTPException:
            pass
    try:
        srv.login(user, pwd)
        srv.sendmail(sender, [to], msg.as_string())
    finally:
        try:
            srv.quit()
        except Exception:
            pass

def read_pwd(prompt):
    # 真终端里不回显；被管道喂输入（自动化测试）时退回普通 input。
    if sys.stdin is not None and sys.stdin.isatty():
        return getpass.getpass(prompt)
    return input(prompt)

def normalize_email(s):
    return (s or "").strip().lower()


def create_user(con, username, name, password, role="student", active=1,
                consent_version="", consent_at="", email="", email_verified_at="",
                is_owner=0, terms_version="", terms_at="", age_confirmed=0):
    salt, h = make_password(password)
    return insert(con, "INSERT INTO users(username,name,role,pwd_hash,salt,active,"
                       "consent_version,consent_at,email,email_verified_at,is_owner,"
                       "terms_version,terms_at,age_confirmed) "
                       "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                  (username, name, role, h, salt, active, consent_version, consent_at,
                   normalize_email(email), email_verified_at or "", 1 if is_owner else 0,
                   terms_version or "", terms_at or "", 1 if age_confirmed else 0))

def check_consent(b):
    if b.get("consent") is not True:
        return "请先阅读并同意《隐私政策》"
    if str(b.get("consent_version") or "") != PRIVACY_VERSION:
        return "隐私政策版本不对，刷新页面再试"
    if b.get("terms") is not True:
        return "请先阅读并同意《用户服务协议》"
    if str(b.get("terms_version") or "") != TERMS_VERSION:
        return "用户服务协议版本不对，刷新页面再试"
    if b.get("age") is not True:
        return "请确认您已年满 18 周岁"
    return ""

def user_by_name(con, username):
    return one(con, "SELECT * FROM users WHERE username=?", (username,))


def user_by_login(con, identifier):
    """登录/查重用：邮箱优先（不区分大小写），其次旧登录名。"""
    ident = (identifier or "").strip()
    if not ident:
        return None
    u = one(con, "SELECT * FROM users WHERE email<>'' AND email=? COLLATE NOCASE",
            (normalize_email(ident),))
    return u or user_by_name(con, ident)


def user_by_email(con, email):
    email = normalize_email(email)
    if not email:
        return None
    return one(con, "SELECT * FROM users WHERE email<>'' AND email=? COLLATE NOCASE", (email,))


def email_taken(con, email, except_user_id=0):
    u = user_by_email(con, email)
    return bool(u and int(u["id"]) != int(except_user_id or 0))

def check_pwd(user, pwd):
    try:
        return hmac.compare_digest(hash_pwd(pwd, user["salt"] or ""), user["pwd_hash"] or "")
    except Exception:
        return False

def public_user(u):
    tv = (u["terms_version"] if "terms_version" in u.keys() else "") or ""
    age = int((u["age_confirmed"] if "age_confirmed" in u.keys() else 0) or 0)
    out = {"id": u["id"], "username": u["username"], "name": u["name"], "role": u["role"],
           "lab_id": (u["lab_id"] if "lab_id" in u.keys() else 0) or 0,
           "email": (u["email"] if "email" in u.keys() else "") or "",
           "email_verified": bool((u["email_verified_at"] if "email_verified_at" in u.keys() else "") or ""),
           "is_owner": bool((u["is_owner"] if "is_owner" in u.keys() else 0) or 0),
           "needs_terms": (tv != TERMS_VERSION or not age)}
    return out

def create_session(con, user_id):
    token = secrets.token_urlsafe(32)
    expires = (datetime.now() + timedelta(days=SESSION_DAYS)).strftime("%Y-%m-%d %H:%M:%S")
    insert(con, "INSERT INTO sessions(token,user_id,expires) VALUES(?,?,?)", (token, user_id, expires))
    return token, expires

def session_user(token):
    """解析会话 + 停用校验。停用检查只做在这里，统一生效。"""
    if not token:
        return None
    con = db()
    try:
        u = one(con, "SELECT u.*, s.expires AS expires FROM sessions s "
                     "JOIN users u ON u.id=s.user_id WHERE s.token=?", (token,))
        if not u:
            return None
        if (u["expires"] or "") < now_str():
            run(con, "DELETE FROM sessions WHERE token=?", (token,))
            return None
        if not u["active"]:
            run(con, "DELETE FROM sessions WHERE user_id=?", (u["id"],))
            return None
        return u
    finally:
        con.close()

# ---- 两个权限函数：全项目只认这两个 ----

def can_read_project(u, p):
    return u["role"] == "pi" or p["owner_id"] == u["id"]

def can_write_project(u, p):
    return u["role"] == "student" and p["owner_id"] == u["id"]

def can_read_media(u, p):
    """结果照片只给课题归属的学生；导师也不能通过接口看明细。"""
    return bool(p) and u["role"] == "student" and p["owner_id"] == u["id"]

# ---- 资料库作用域：课题组共用一份；个人空间每人一份 ----
# scope_id > 0  = 课题组（用 labs.id）
# scope_id < 0  = 个人空间（用 -users.id）
def visible_scopes(u):
    ids = []
    lab = int(u.get("lab_id") or 0)
    if lab:
        ids.append(lab)
    ids.append(-int(u["id"]))
    return ids

def current_scope(u):
    lab = int(u.get("lab_id") or 0)
    return lab if lab else -int(u["id"])

def scope_sql(u, alias=""):
    """说明书用：课题组 + 自己的个人空间。"""
    ids = visible_scopes(u)
    col = (alias + "." if alias else "") + "scope_id"
    return col + " IN (" + ",".join("?" for _ in ids) + ")", tuple(ids)

def personal_scope_sql(u, alias=""):
    """技能/标签用：永远只属于自己的那一份。"""
    col = (alias + "." if alias else "") + "scope_id"
    return col + " = ?", (-int(u["id"]),)

def current_personal_scope(u):
    return -int(u["id"])

def scope_ok(row, u):
    return bool(row) and int(row.get("scope_id") or 0) in visible_scopes(u)

# ---- 从子对象找所属课题（归属靠继承，子表不加 owner_id） ----

def project_of_phase(con, phase_id):
    return one(con, "SELECT p.* FROM projects p JOIN phases ph ON ph.project_id=p.id WHERE ph.id=?",
               (phase_id,))

def project_of_goal(con, goal_id):
    return one(con, """SELECT p.* FROM projects p
                       JOIN phases ph ON ph.project_id=p.id
                       JOIN goals g ON g.phase_id=ph.id WHERE g.id=?""", (goal_id,))

def project_of_experiment(con, eid):
    return one(con, """SELECT p.* FROM projects p
                       JOIN phases ph ON ph.project_id=p.id
                       JOIN experiments e ON e.phase_id=ph.id WHERE e.id=?""", (eid,))

def media_for(con, eid):
    return rows(con, "SELECT id,kind,w,h,bytes,caption,created FROM media"
                     " WHERE experiment_id=? ORDER BY id", (eid,))

def img_ext(data):
    """只认三种：JPG / PNG / WebP（前端会先压成 JPEG）。"""
    if data[:3] == b"\xff\xd8\xff":
        return "jpg"
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "webp"
    return ""

# ---- 标签 ----

def load_aliases(raw):
    try:
        v = json.loads(raw or "[]")
    except (ValueError, TypeError):
        return []
    if not isinstance(v, list):
        return []
    return [str(x).strip()[:40] for x in v if str(x).strip()][:8]

def dump_aliases(items):
    out = []
    for x in items or []:
        s = str(x).strip()[:40]
        if s and s not in out:
            out.append(s)
    return json.dumps(out[:8], ensure_ascii=False)

def tags_of(con, eid, u=None):
    sql = """SELECT t.id,t.name,t.kind,t.color FROM tags t
             JOIN experiment_tags et ON et.tag_id=t.id
             WHERE et.experiment_id=?"""
    args = [eid]
    if u:
        sc, sa = personal_scope_sql(u, "t")
        sql += " AND " + sc
        args += list(sa)
    sql += " ORDER BY t.name"
    return rows(con, sql, tuple(args))

def all_tags(con, u):
    sc, sa = personal_scope_sql(u, "t")
    out = rows(con, f"""SELECT t.*, (SELECT COUNT(*) FROM experiment_tags et
                                        WHERE et.tag_id=t.id) uses
                        FROM tags t WHERE {sc} ORDER BY uses DESC, t.name""", sa)
    for t in out:
        t["aliases"] = load_aliases(t["aliases"])
    return out


# ---- 说明书库 ----
DOCS_DIR = os.path.join(os.path.dirname(os.path.abspath(DB_PATH)), "docs")

# 这些词开头的短行，基本可以当小节标题
_SEC_WORDS = ("原理", "材料", "试剂", "组成", "储存", "操作", "实验步骤", "步骤", "流程",
              "注意事项", "注意", "常见问题", "问题", "附录", "说明", "体系", "配置",
              "配方", "计算", "方法", "结果", "参考", "产品", "规格")

# 英文说明书里常见的节标题（整行就是这几个词，或 "Spin Protocol" 这种短语）
_EN_HEAD_RE = re.compile(
    r"^(?:(?:general|brief|detailed|quick|spin|vacuum|enzymatic|optional)\s+)?"
    r"(?:introduction|overview|principle|protocol|procedure|materials?|equipment|"
    r"kit contents|storage|preparing reagents|reagents?|guideline[s]?|"
    r"troubleshooting(?: guide)?|ordering|appendix|notes?|references?|"
    r"illustrated protocol|specifications?|kit contents/storage and stability"
    r")(?:\s+(?:protocol|guide|and stability|steps?))?$",
    re.I)


def _read_toc(lines):
    """从"标题……页码"这种目录行里拿标题。"""
    out = []
    for l in lines:
        m = re.match(r"^\s*(.{3,90}?)\s*[.·]{4,}\s*(\d{1,3})\s*$", l)
        if m:
            t = m.group(1).strip(" .·\t")
            if t and t not in out:
                out.append(t)
    return out


def _clean_lines(text, drop_first=None):
    """去标题行、纯页码行、反复出现的页眉页脚。"""
    lines = [l.rstrip() for l in (text or "").splitlines()]
    if drop_first:
        for i, l in enumerate(lines[:3]):
            s = l.strip()
            if s and (drop_first[:12] in s or "使用说明" in s or "说明书" in s):
                lines = lines[:i] + lines[i + 1:]
                break
    lines = [l for l in lines if not re.fullmatch(r"\s*\d{1,3}\s*", l)]
    from collections import Counter
    norm = lambda s: re.sub(r"\s+", " ", s).strip().lower()
    cnt = Counter(norm(l) for l in lines if l.strip() and len(l) <= 60)
    out = []
    for l in lines:
        s = l.strip()
        if s and len(s) <= 60 and not re.match(r"^\d", s) and cnt[norm(l)] >= 4:
            continue          # 页眉页脚
        out.append(l)
    return out


def _read_toc(lines):
    """从"标题……页码"这种目录行里拿标题。"""
    out = []
    for l in lines:
        m = re.match(r"^\s*(.{3,90}?)\s*[.·]{4,}\s*(\d{1,3})\s*$", l)
        if m:
            t = m.group(1).strip(" .·\t")
            if t and t not in out:
                out.append(t)
    return out


def _words(s):
    s = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff]+", " ", (s or "").lower())
    return [w for w in s.split() if len(w) >= 2]


def _match_heading(line, head):
    """目录标题和正文那一行经常不完全一样（多页眉、少后缀），按词重合度认。"""
    s = (line or "").strip()
    if not s or len(s) > 60 or s.endswith(("。", "，", "；", "：", ".", ":", ";", "!", "?")):
        return False
    if len(s.split()) > 8:
        return False
    lw = " ".join(_words(s))
    hw = _words(head)
    if not hw or not lw:
        return False
    hit = sum(1 for w in hw if w in lw or (len(w) >= 4 and w[:5] in lw))
    need = 1 if len(hw) == 1 else 2
    return hit >= need and hit / len(hw) >= 0.6


def _split_by_toc(lines, heads):
    """按目录切正文。"""
    last_toc = 0
    for i, l in enumerate(lines):
        if re.search(r"[.·]{4,}\s*\d{1,3}\s*$", l):
            last_toc = i
    marks, pos = [], last_toc
    for h in heads:
        if len(h) < 3:
            continue
        for i in range(pos, len(lines)):
            if _match_heading(lines[i], h):
                marks.append((i, lines[i].strip()))
                pos = i + 1
                break
    if len(marks) < 3:
        return []
    secs = []
    for k, (i, head) in enumerate(marks):
        end = marks[k + 1][0] if k + 1 < len(marks) else len(lines)
        body = "\n".join(lines[i + 1:end]).strip()
        if body:
            secs.append((head[:60], body))
    return secs


_SENT_END = ("。", "，", "；", "：", ".", ",", ";", ":", "!", "?", "！", "？", "）", ")")


def _blocks(lines):
    blocks, cur = [], []
    for l in lines:
        if l.strip():
            cur.append(l)
        elif cur:
            blocks.append(cur)
            cur = []
    if cur:
        blocks.append(cur)
    return blocks


def _is_heading_text(s):
    s = (s or "").strip()
    if not s or len(s) > 50:
        return False
    if s.endswith(_SENT_END):
        return False
    if re.fullmatch(r"[\d\W]+", s):
        return False
    return len(s.split()) <= 8


def _split_by_blocks(lines):
    """按空行分段，段首那一行像标题就当小节标题。语言无关。"""
    secs, head, buf = [], "", []
    for b in _blocks(lines):
        first = b[0].strip()
        if _is_heading_text(first):
            if buf:
                secs.append((head or "开头", "\n".join(buf)))
                buf = []
            head = first
            buf.extend(b[1:])
        else:
            buf.extend(b)
    if buf:
        secs.append((head or "开头", "\n".join(buf)))
    return [(h, t.strip()) for h, t in secs if t.strip()]


def _split_by_lines(lines):
    """没有空行分段时的兜底：短行 + 下一行明显是正文 → 当标题。"""
    from collections import Counter
    norm = lambda s: re.sub(r"\s+", " ", s).strip().lower()
    cnt = Counter(norm(l) for l in lines if l.strip())
    secs, head, buf = [], "", []
    for i, raw in enumerate(lines):
        s = raw.strip()
        if not s:
            continue
        is_head = False
        if (3 <= len(s) <= 50 and not s.endswith(_SENT_END)
                and s.count(" ") <= 7 and cnt[norm(s)] == 1
                and not re.fullmatch(r"[\d\W]+", s)):
            nxt = next((l.strip() for l in lines[i + 1:] if l.strip()), "")
            if len(nxt) > max(40, len(s) * 2):
                is_head = True
        if is_head:
            if buf:
                secs.append((head or "开头", "\n".join(buf)))
                buf = []
            head = s
        else:
            buf.append(raw)
    if buf:
        secs.append((head or "开头", "\n".join(buf)))
    return [(h, t.strip()) for h, t in secs if t.strip()]


def _pack(secs, limit=1200):
    """每张卡不超过 limit 字，太长就按段落切开。"""
    out = []
    for h, b in secs:
        if len(b) <= limit:
            out.append((h[:60] or "正文", b))
            continue
        parts, buf = [], ""
        for para in b.split("\n"):
            if len(buf) + len(para) + 1 > limit and buf.strip():
                parts.append(buf.strip())
                buf = ""
            buf += para + "\n"
        if buf.strip():
            parts.append(buf.strip())
        for i, c in enumerate(parts):
            name = h if i == 0 else f"{h}（续 {i}）"
            out.append((name[:60] or "正文", c))
    return out[:120]


def _reflow(body):
    """PDF 抽出来的文字常在半句处换行；把没结束的句子接回去，阅读才顺。"""
    out = []
    for raw in (body or "").splitlines():
        s = raw.strip()
        if not s:
            if out and out[-1] != "":
                out.append("")
            continue
        if out and out[-1] and not out[-1].endswith((".", "!", "?", "。", "！", "？",
                                                     ":", "：", "。", "；", ";")):
            prev = out[-1]
            # 上一行本身像小标题（短、没有句号、带编号），就别把它和正文粘在一起
            looks_head = len(prev) <= 30 and bool(
                re.match(r"^(\d{1,2}(?:\.\d{1,2}){0,2}[\.、\)）]|[一二三四五六七八九十]+[、\.]|[•·\-])\s*\S", prev))
            if looks_head:
                out.append(s)
                continue
            first = s[0]
            cjk = "\u4e00" <= first <= "\u9fff"
            if first.islower() or cjk:
                joiner = "" if cjk else " "
                if out[-1].endswith((" ", "，")):
                    joiner = ""
                out[-1] = out[-1] + joiner + s
                continue
        out.append(s)
    return "\n".join(out).strip()


def split_sections(text, drop_first=None):
    """把说明书切成小节。优先目录 → 空行分段 → 短行标题 → 整篇分段。"""
    lines = _clean_lines(text, drop_first)
    toc = _read_toc(lines)
    if len(toc) >= 3:
        by_toc = _split_by_toc(lines, toc)
        if len(by_toc) >= 3:
            return _pack([(h, _reflow(b)) for h, b in by_toc])
    secs = _split_by_blocks(lines)
    if len(secs) < 2:
        secs = _split_by_lines(lines)
    if len(secs) < 2:
        secs = [("全文", "\n".join(lines).strip() or (text or ""))]
    return _pack([(h, _reflow(b)) for h, b in secs])


STARTER_MANUALS = [
    {
        "title": "无缝克隆试剂盒 使用说明（示例）",
        "brand": "示例 · 通用",
        "category": "分子",
        "text": """无缝克隆试剂盒 使用说明（示例文本，实际请以厂商说明书为准）

一、原理
本试剂盒利用外切酶在片段末端产生单链突出，使插入片段与线性化载体按同源臂退火连接。
反应不依赖限制性酶切位点，适合任意位置的片段插入。

二、体系配置
1. 推荐摩尔比
片段与载体的摩尔比推荐 3:1。片段较短（小于 500 bp）时可提高到 5:1。
2. 用量计算
载体用量 = 载体长度(bp) × 0.02 ng，例如 3000 bp 的载体取 60 ng。
片段用量 = 片段长度(bp) × 0.02 ng × 摩尔比。
3. 体积上限提示
各组分计算出的体积如果超过 10 μL，一律按 10 μL 取用，不足部分用无菌水补齐。
总体积固定为 20 μL。

三、操作步骤
1. 载体线性化并跑胶回收，测定浓度。
2. 按上表计算用量，依次加入无菌水、缓冲液、载体、片段、连接酶。
3. 50℃ 反应 15 分钟，随后立即置于冰上。
4. 取 5 μL 转化，剩余可存 -20℃。

四、注意事项
1. 载体与片段末端若有同源序列以外的碱基，会降低效率，必要时先做末端修平。
2. 反应时间超过 30 分钟不会提高效率，反而增加非特异连接。
3. 同源臂长度建议 15–25 bp，GC 含量 40%–60%。

五、储存
-20℃ 保存，避免反复冻融。缓冲液解冻后应充分混匀再使用。""",
    },
    {
        "title": "2×Taq PCR Mix 使用说明（示例）",
        "brand": "示例 · 通用",
        "category": "分子",
        "text": """2×Taq PCR Mix 使用说明（示例文本，实际请以厂商说明书为准）

一、产品组成
2×Taq PCR Mix 含 Taq DNA 聚合酶、dNTP、Mg2+ 与反应缓冲液，使用时只需加入模板与引物。

二、反应体系
1. 标准体系（50 μL）
2×Taq PCR Mix 25 μL，上游引物（10 μM）1 μL，下游引物（10 μM）1 μL，
模板 DNA 1–2 μL，无菌水补足至 50 μL。
2. 小体积体系（20 μL）
各组分按比例减半，模板不低于 0.5 μL，避免移液误差。

三、循环参数
1. 预变性 95℃ 3 分钟。
2. 变性 95℃ 30 秒，退火 55–60℃ 30 秒，延伸 72℃ 每分钟 1 kb，共 30–35 个循环。
3. 终延伸 72℃ 5 分钟。

四、注意事项
1. 退火温度建议先按引物 Tm 减 5℃ 设定。
2. 扩增产物超过 3 kb 时，延伸时间按每分钟 1.5 kb 计算。
3. 反复冻融会降低酶活，建议分装保存。

五、储存
-20℃ 保存，有效期 12 个月。""",
    },
    {
        "title": "胶回收试剂盒 使用说明（示例）",
        "brand": "示例 · 通用",
        "category": "分子",
        "text": """胶回收试剂盒 使用说明（示例文本，实际请以厂商说明书为准）

一、原理
在高盐条件下，DNA 吸附于硅胶膜，杂质随洗涤液流出，最后用低盐缓冲液洗脱。

二、操作步骤
1. 紫外灯下切取目的条带，尽量切除多余胶块，称重。
2. 按 1 mg 胶加 1 μL 溶胶液的比例加入溶胶液，55℃ 水浴至完全溶解，期间颠倒混匀。
3. 将溶液转移至吸附柱，12000 rpm 离心 1 分钟，弃滤液。
4. 加 500 μL 洗涤液，12000 rpm 离心 1 分钟，重复一次。
5. 空柱再离心 2 分钟，去除残留乙醇。
6. 将吸附柱放入新离心管，加 30 μL 洗脱液，室温静置 2 分钟，12000 rpm 离心 1 分钟。

三、提高回收率的小技巧
1. 洗脱液提前 60℃ 预热，回收率可提高约 20%。
2. 第一次洗脱的液体可以重新加回柱内再洗一次。
3. 洗脱体积小于 20 μL 时回收率下降明显。

四、注意事项
1. 溶胶不彻底会显著降低回收率，务必确认无胶块残留。
2. 洗涤液含乙醇，使用前确认已按要求加入无水乙醇。
3. 回收产物避免反复冻融，建议 -20℃ 保存。

五、储存
试剂盒室温保存，溶胶液低温可能出现沉淀，37℃ 溶解后使用。""",
    },
]


def seed_manuals(con):
    if one(con, "SELECT id FROM manuals LIMIT 1"):
        return 0
    for m in STARTER_MANUALS:
        secs = split_sections(m["text"], drop_first=m["title"])
        mid = insert(con,
                     "INSERT INTO manuals(title,brand,category,kind,ext,text,chars,size,uploaded_by)"
                     " VALUES(?,?,?,?,?,?,?,?,?)",
                     (m["title"], m["brand"], m["category"], "text", "txt", m["text"],
                      len(m["text"]), len(m["text"].encode("utf-8")), 0))
        for i, (h, b) in enumerate(secs):
            insert(con, "INSERT INTO manual_sections(manual_id,idx,heading,body) VALUES(?,?,?,?)",
                   (mid, i, h, b))
    return len(STARTER_MANUALS)


# 常见试剂 / 仪器厂商：说明书里出现就当作品牌（顺序即优先级）
VENDOR_HINTS = [
    ("omega bio-tek", "Omega Bio-tek"), ("omega bio tek", "Omega Bio-tek"),
    ("new england biolabs", "NEB"), ("neb ", "NEB"),
    ("takara", "TaKaRa"), ("宝生物", "TaKaRa"),
    ("vazyme", "诺唯赞 Vazyme"), ("诺唯赞", "诺唯赞 Vazyme"),
    ("transgen", "TransGen 全式金"), ("全式金", "TransGen 全式金"),
    ("tiangen", "TIANGEN 天根"), ("天根", "TIANGEN 天根"),
    ("yeasen", "翊圣 Yeasen"), ("翊圣", "翊圣 Yeasen"),
    ("novoprotein", "近岸蛋白 Novoprotein"), ("近岸", "近岸蛋白 Novoprotein"),
    ("beyotime", "碧云天 Beyotime"), ("碧云天", "碧云天 Beyotime"),
    ("solarbio", "索莱宝 Solarbio"), ("索莱宝", "索莱宝 Solarbio"),
    ("qiagen", "QIAGEN"), ("promega", "Promega"),
    ("thermo", "Thermo Fisher"), ("invitrogen", "Invitrogen"),
    ("sigma", "Sigma-Aldrich"), ("bio-rad", "Bio-Rad"), ("biorad", "Bio-Rad"),
    ("roche", "Roche"), ("gibco", "Gibco"), ("axygen", "Axygen"),
    ("eppendorf", "Eppendorf"), ("abcam", "Abcam"), ("merck", "Merck"),
    ("cytiva", "Cytiva"), ("mclab", "MCLAB"), ("biomiga", "Biomiga"),
]


def detect_brand(text, name=""):
    """从正文和文件名里认厂商。认不出就返回空。"""
    low = (text or "").lower()
    for key, label in VENDOR_HINTS:
        if key in low:
            return label
    low_name = (name or "").lower()
    for key, label in VENDOR_HINTS:
        if key.strip() and key in low_name:
            return label
    # 正文里没写厂商时，标题里带 ® / ™ 的那一行往往是产品线，不当品牌用
    return ""


def clean_title(title, brand=""):
    """标题里不要把品牌再写一遍。"""
    t = re.sub(r"\s+", " ", (title or "").replace("_", " ")).strip(" -·")
    if brand:
        stems = {brand}
        for part in re.split(r"[\s·]+", brand):
            if len(part) >= 3:
                stems.add(part)
        for s in stems:
            t = re.sub(r"[\s\-·,，]*" + re.escape(s) + r"\s*$", "", t, flags=re.I).strip(" -·,，")
    return t or title


def manual_brief(con, m):
    m["sections"] = one(con, "SELECT COUNT(*) c FROM manual_sections WHERE manual_id=?", (m["id"],))["c"]
    return m


# ---- 说明书 → AI 提炼 / 翻译 ----

MANUAL_AI_SYS = """你是实验室方法学助手。用户给你一份试剂盒或试剂的说明书，请提炼出「实验员真正需要照着做的信息」，做成 3-6 个模块。

要求：
- kind 只能是：体系 / 计算 / 步骤 / 注意 / 储存 / 其他
- title 是这一块的短标题，不超过 12 字
- points 是短句要点，每条不超过 40 字；数值、单位、温度、时间必须和原文一致，不要编造
- 忽略：公司介绍、产品优势、订购信息、图表标注、页眉页脚、参考文献
- 原文是英文时，全部输出中文（试剂名、酶名可保留英文）

只输出 JSON：
{"lang":"zh 或 en","brand":"厂商名，没有就空字符串","title":"说明书标题（不含厂商名）","modules":[{"kind":"体系","title":"反应体系","points":["..."]}]}"""

TRANS_SYS = """把这段实验说明书原文翻译成中文。

要求：
- 试剂名、酶名、引物名的英文保留，可在括号里补中文
- 数字、单位、温度、时间、转速、体积必须原样保留
- 逐条翻译，不要省略步骤，不要做总结

只输出 JSON：{"text":"翻译后的中文文本"}"""


def manual_modules(text, cfg=None):
    """让模型挑出对实验员重要的部分，做成模块。失败抛 AIError。"""
    j = ai_json(MANUAL_AI_SYS, "说明书正文：\n\n" + (text or "")[:14000], timeout=120, cfg=cfg)
    mods = []
    for m in (j.get("modules") or [])[:8]:
        if not isinstance(m, dict):
            continue
        pts = [str(p).strip()[:120] for p in (m.get("points") or []) if str(p).strip()][:10]
        if not pts:
            continue
        mods.append({"kind": str(m.get("kind") or "其他")[:6],
                     "title": str(m.get("title") or "").strip()[:40] or "要点",
                     "points": pts})
    if not mods:
        raise AIError("模型没有给出可用的要点")
    return {"lang": (str(j.get("lang") or "")).lower(),
            "brand": str(j.get("brand") or "").strip()[:40],
            "title": str(j.get("title") or "").strip()[:80],
            "modules": mods}


MANUAL_PHOTO_SYS = """你收到同一本实验说明书的若干张手机照片，按拍摄顺序排列。请只提取你能确认属于说明书正文的信息，做成 3-6 个模块。

要求：
- 只有确信内容来自说明书正文时才提取；封面、广告、发票、快递单、手写便签、空白页直接忽略
- 照片模糊、反光、被手指挡住的地方不要猜，宁可不写
- 不要补充照片里没有的数字、单位、条件；不要改写原文含义，不要造假
- 全部输出中文（试剂名、酶名可保留英文）
- 如果一张可用的照片都没有，modules 返回空数组

只输出 JSON：
{"lang":"zh 或 en","brand":"厂商名，没有就空字符串","title":"说明书标题（不含厂商名）","modules":[{"kind":"体系","title":"反应体系","points":["..."]}]}"""


def manual_modules_from_images(paths, ocr_text="", cfg=None):
    """把拍照的几页交给模型，让它自己判断哪些是说明书正文。"""
    imgs = []
    for p in (paths or [])[:6]:
        try:
            with open(p, "rb") as f:
                imgs.append(base64.b64encode(f.read()).decode("ascii"))
        except OSError:
            continue
    if not imgs:
        raise AIError("没有可用的照片")
    hint = "按顺序共 %d 张照片。\n" % len(imgs)
    if (ocr_text or "").strip():
        hint += ("下面是我在本机 OCR 读到的文字，可能有识别错误，只能当线索，不要照抄错的地方：\n"
                 + ocr_text[:4000] + "\n")
    hint += "请按要求输出 JSON。"
    j = ai_json(MANUAL_PHOTO_SYS, hint, images=imgs, timeout=180)
    out = {"lang": (str(j.get("lang") or "")).lower(),
           "brand": str(j.get("brand") or "").strip()[:40],
           "title": str(j.get("title") or "").strip()[:80],
           "modules": []}
    for m in (j.get("modules") or [])[:8]:
        if not isinstance(m, dict):
            continue
        pts = [str(p).strip()[:120] for p in (m.get("points") or []) if str(p).strip()][:10]
        if not pts:
            continue
        out["modules"].append({"kind": str(m.get("kind") or "其他")[:6],
                               "title": str(m.get("title") or "").strip()[:40] or "要点",
                               "points": pts})
    if not out["modules"]:
        raise AIError("模型认为这些照片里没有能确认的说明书内容（可能太模糊，或者拍的不是说明书）")
    return out


def manual_translate(text, cfg=None):
    """分批翻译，单批约 3500 字，最多 6 批。"""
    chunks, buf = [], ""
    for para in (text or "").splitlines():
        if len(buf) + len(para) > 3500 and buf.strip():
            chunks.append(buf)
            buf = ""
        buf += para + "\n"
    if buf.strip():
        chunks.append(buf)
    chunks = chunks[:6]
    parts = []
    for c in chunks:
        j = ai_json(TRANS_SYS, "原文：\n\n" + c, timeout=120)
        t = str(j.get("text") or "").strip()
        if t:
            parts.append(t)
    if not parts:
        raise AIError("模型没有返回译文")
    return "\n\n".join(parts)

def project_of_step(con, sid):
    return one(con, """SELECT p.* FROM projects p
                       JOIN phases ph ON ph.project_id=p.id
                       JOIN experiments e ON e.phase_id=ph.id
                       JOIN steps s ON s.experiment_id=e.id WHERE s.id=?""", (sid,))

def touch_project(con, project_id):
    """维护 projects.updated_at。

    施工指令 §9 给了两个方案，这里用的是**方案一**（显式 touch）：
    每个写操作后调用本函数，不使用「max(updated_at, experiments.created)」的降级方案。
    """
    if not project_id:
        return
    run(con, "UPDATE projects SET updated_at=? WHERE id=?", (now_str(), project_id))

def invite_error(inv):
    """邀请码可用返回 None，否则返回错误文案。"""
    if not inv:
        return "邀请码不存在"
    if inv["revoked"]:
        return "邀请码已作废"
    if inv["used_by"]:
        return "邀请码已被使用"
    if (inv["expires"] or "") < now_str():
        return "邀请码已过期"
    return None

def get_invite(code):
    con = db()
    try:
        return one(con, "SELECT * FROM invites WHERE code=?", (code,))
    finally:
        con.close()

def gen_invite_code():
    # 去掉 0/O/1/I 这类容易抄错的字符
    alpha = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    return "".join(secrets.choice(alpha) for _ in range(10))

# --------------------------------------------------------------------------
# 演示数据
# --------------------------------------------------------------------------
# 模板步骤：(步骤文本, 参数 dict)

TPL_PCR = [
    ("配 PCR 体系", {"体系": "25 μL", "Taq": "2×Taq Mix 12.5 μL", "引物": "各 1 μL", "模板": "1 μL"}),
    ("跑 PCR", {"Tm": "58℃", "退火": "30 s", "延伸": "1 min", "循环": "32"}),
    ("琼脂糖凝胶电泳", {"胶浓度": "1%", "电压": "120 V"}),
    ("记录条带", {"A260/280": ">1.8"}),
]

TPL_GEL = [
    ("紫外灯下切取目的条带", {"胶浓度": "1%"}),
    ("溶胶", {"温度": "50℃"}),
    ("柱纯化并洗脱", {"洗脱": "30 μL"}),
    ("NanoDrop 测浓度", {"A260/280": ">1.8"}),
]

TPL_GIBSON = [
    ("设计引物：插入片段两端加 20–25 bp 同源臂，检查是否移码", {"同源臂": "22 bp", "Tm": "58.6℃"}),
    ("PCR 扩增插入片段（Q5 高保真酶）", {"Tm": "60℃", "延伸": "30 s/kb", "循环": "30"}),
    ("1% 琼脂糖凝胶电泳验证条带", {"电压": "120 V"}),
    ("胶回收目的片段", {"洗脱体积": "30 μL"}),
    ("载体单酶切线性化", {"温度": "37℃", "时间": "2 h"}),
    ("线性化载体纯化", {"洗脱体积": "30 μL"}),
    ("NanoDrop 测浓度，计算摩尔比", {"插入:载体": "2:1"}),
    ("Gibson 无缝连接", {"温度": "50℃"}),
    ("转化 DH5α 感受态", {"热激": "42℃ 45 s", "复苏": "1 h"}),
    ("涂布 Kan 抗性平板，37℃ 倒置过夜", {"抗性": "Kan 50 μg/mL"}),
]

TPL_TRANSFORM = [
    ("取 -80℃ 感受态 DH5α，冰上融化", {}),
    ("加入连接产物，轻弹混匀，冰浴", {"体积": "5 μL"}),
    ("42℃ 热激后立即冰浴", {"热激": "42℃ 45 s"}),
    ("加 SOC 复苏", {"体积": "500 μL", "转速": "200 rpm"}),
    ("涂布抗性平板，37℃ 倒置过夜", {"抗性": "Kan"}),
]

TPL_DIGEST = [
    ("配酶切体系", {"体系": "20 μL", "酶": "1 μL"}),
    ("37℃ 酶切", {"温度": "37℃"}),
    ("电泳验证酶切片段", {"电压": "120 V"}),
    ("判读并记录", {"预期": "2.1 kb + 0.8 kb"}),
]

TPL_REAR = [
    ("配制幼虫饲料", {"浓度": "2%"}),
    ("换水并投喂", {"水量": "500 mL", "密度": "200 头/盒"}),
    ("记录密度与死淘", {"温度": "26℃", "湿度": "70%"}),
]

TPL_BLOOD = [
    ("准备血餐", {"体积": "2 mL", "温度": "37℃"}),
    ("转移成蚊至饲血笼", {"虫龄": "3–5 天"}),
    ("饲血 30 min", {"时间": "30 min"}),
    ("记录吸血率与死亡", {"指标": "吸血率"}),
]

TPL_FLIGHT = [
    ("单虫转移至飞行管", {"温度": "25℃", "湿度": "65%"}),
    ("记录飞行时间与距离", {"时长": "5 min"}),
    ("数据录入", {"样本": "30 只"}),
]

def _tpl(con, name, category, desc, steps, uses=0, last_used="", source="builtin", scope_id=0):
    tid = insert(con, "INSERT INTO templates(name,category,desc,uses,last_used,source,scope_id)"
                      " VALUES(?,?,?,?,?,?,?)",
                 (name, category, desc, uses, last_used, source, scope_id))
    for i, (text, params) in enumerate(steps, 1):
        insert(con, "INSERT INTO template_steps(template_id,seq,text,params) VALUES(?,?,?,?)",
               (tid, i, text, dump_params(params)))
    return tid

def _goal(con, phase_id, name, status="planned", done_date="", seq=0):
    return insert(con, "INSERT INTO goals(phase_id,name,status,done_date,seq) VALUES(?,?,?,?,?)",
                  (phase_id, name, status, done_date, seq))

def _exp(con, phase_id, goal_id, name, status, planned_date, tpl_id, tpl_name, steps,
         done_n=0, notes="", results=None, category=None):
    eid = insert(con,
                 "INSERT INTO experiments(phase_id,goal_id,name,status,planned_date,notes,"
                 "template_id,template_name,category) VALUES(?,?,?,?,?,?,?,?,?)",
                 (phase_id, goal_id, name, status, planned_date, notes, tpl_id, tpl_name,
                  category or tpl_name or "其他"))
    results = results or {}
    for i, (text, params) in enumerate(steps, 1):
        st = "done" if i <= done_n else "todo"
        insert(con, "INSERT INTO steps(experiment_id,seq,text,params,status,result) VALUES(?,?,?,?,?,?)",
               (eid, i, text, dump_params(params), st, results.get(i, "")))
    return eid

def seed_templates(con, scope_id=0):
    """内置模板库。返回 {短键: template_id}，单人演示与多角色演示共用。"""
    today = date.today()
    d = lambda n: (today + timedelta(days=n)).isoformat()
    tpl = lambda *a, **kw: _tpl(con, *a, scope_id=scope_id, **kw)
    return {
        "pcr": tpl("PCR 扩增", "分子", "配体系 → 上机 → 电泳确认", TPL_PCR,
                   uses=8, last_used=d(-3)),
        "gel": tpl("胶回收", "分子", "切胶 → 溶胶 → 柱纯化", TPL_GEL,
                   uses=6, last_used=d(-4)),
        "gibson": tpl("无缝克隆（Gibson Assembly）", "分子",
                      "插入片段 + 线性化载体 → Gibson 连接 → 转化", TPL_GIBSON,
                      uses=3, last_used=d(-3)),
        "transform": tpl("大肠杆菌转化", "分子", "热激转化 DH5α", TPL_TRANSFORM,
                         uses=5, last_used=d(-3)),
        "digest": tpl("酶切验证", "分子", "单/双酶切 + 电泳判读", TPL_DIGEST,
                      uses=5, last_used=d(-8)),
        "rear": tpl("幼虫饲养换水", "饲养", "配饲料 → 换水投喂 → 记密度", TPL_REAR,
                    uses=12, last_used=d(-1)),
        "blood": tpl("成蚊饲血", "饲养", "血餐 → 装笼 → 记录吸血率", TPL_BLOOD,
                     uses=4, last_used=d(-9)),
        "flight": tpl("飞行能力测试", "行为", "单虫飞行管测试", TPL_FLIGHT,
                      uses=2, last_used=d(-15)),
    }

def _project(con, name, desc="", code="", owner_id=0, assigned_by=0,
             assigned_at="", origin_id="", updated_at=""):
    return insert(con,
                  "INSERT INTO projects(name,code,desc,owner_id,assigned_by,assigned_at,origin_id,updated_at)"
                  " VALUES(?,?,?,?,?,?,?,?)",
                  (name, code, desc, owner_id, assigned_by, assigned_at, origin_id,
                   updated_at or now_str()))

def seed(con):
    """单人版演示数据：一个课题。（迁移后这类老数据都归导师账号）"""
    today = date.today()
    d = lambda n: (today + timedelta(days=n)).isoformat()
    t = seed_templates(con)

    pid = _project(con, "白纹伊蚊 CYP6 基因功能验证",
                   "分子克隆 · 蚊虫饲养 · 行为与生理，三条线并行推进", code="AE-CYP6")
    ph1 = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                 (pid, "分子实验", 1, "克隆、转化、酶切验证"))
    ph2 = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                 (pid, "蚊虫饲养", 2, "幼虫饲养、成蚊饲血"))
    ph3 = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                 (pid, "行为与生理", 3, "飞行能力、吸血量、存活率"))

    # ---- 模块 A：分子实验 ----
    g1 = _goal(con, ph1, "构建 pMD19-CYP6 克隆载体", "running", "", 1)
    g2 = _goal(con, ph1, "构建 pCAMBIA1300-CYP6 表达载体", "planned", "", 2)

    _exp(con, ph1, g1, "PCR 扩增 CYP6 片段", "done", d(-3), t["pcr"], "PCR 扩增", TPL_PCR, done_n=4,
         results={1: "25 μL 体系，引物各 1 μL", 2: "条带单一，~1.2 kb",
                  3: "与预期大小一致", 4: "浓度 210 ng/μL"})
    _exp(con, ph1, g1, "胶回收 PCR 产物", "done", d(-2), t["gel"], "胶回收", TPL_GEL, done_n=4,
         results={1: "切胶干净", 2: "完全溶解", 3: "洗脱 30 μL", 4: "42 ng/μL"})
    _exp(con, ph1, g1, "无缝克隆连接 pMD19-CYP6", "running", d(0), t["gibson"],
         "无缝克隆（Gibson Assembly）", TPL_GIBSON, done_n=6,
         notes="前两次连接效率低，这次把插入片段量加到 60 ng。",
         results={1: "同源臂 22 bp，Tm 58.6℃", 2: "退火 60℃，条带单一", 3: "与预期一致",
                  4: "回收 42 ng/μL", 5: "37℃ 2 h 完全线性化", 6: "浓度 88 ng/μL"})
    _exp(con, ph1, g1, "转化 DH5α", "planned", d(1), t["transform"], "大肠杆菌转化", TPL_TRANSFORM)
    _exp(con, ph1, g1, "酶切验证重组质粒", "planned", d(2), t["digest"], "酶切验证", TPL_DIGEST)
    # g2 还没有任何实验：目标没开始，一次都没做

    # ---- 模块 B：蚊虫饲养 ----
    b1 = _goal(con, ph2, "建立稳定幼虫种群（≥200 头/盒）", "done", d(-6), 1)
    b2 = _goal(con, ph2, "获得第一批吸血成蚊", "running", "", 2)

    _exp(con, ph2, b1, "幼虫换水投喂", "done", d(-10), 0, "", TPL_REAR[:2],
         done_n=2, results={1: "2% 饲料", 2: "两盒共 480 头"},
         category="幼虫饲养换水")
    _exp(con, ph2, b1, "幼虫换水投喂", "done", d(-7), 0, "", TPL_REAR[:2],
         done_n=2, results={1: "补饲料", 2: "300 头/盒，发育正常"},
         category="幼虫饲养换水")
    _exp(con, ph2, b2, "幼虫换水投喂", "running", d(0), 0, "", TPL_REAR, done_n=1,
         notes="B 盒幼虫偏小，饲料减半。", results={1: "2% 饲料已配好"},
         category="幼虫饲养换水")
    _exp(con, ph2, b2, "幼虫换水投喂", "planned", d(2), 0, "", TPL_REAR, category="幼虫饲养换水")
    _exp(con, ph2, b2, "成蚊饲血（第一批）", "planned", d(3), 0, "", TPL_BLOOD, category="成蚊饲血")

    # ---- 模块 C：行为与生理 ----
    c1 = _goal(con, ph3, "完成飞行能力基线测试（30 只）", "running", "", 1)
    c2 = _goal(con, ph3, "测定吸血量与存活率", "planned", "", 2)

    _exp(con, ph3, c1, "飞行管校准（预实验）", "planned", d(0), 0, "",
         [("清点飞行管并编号 1–20", {"数量": "20"}),
          ("空管试跑，确认计时器与光源", {})], category="设备准备")
    _exp(con, ph3, c1, "飞行能力测试（第一批）", "planned", d(4), 0, "", TPL_FLIGHT,
         category="飞行能力测试")
    _exp(con, ph3, c2, "吸血量测定", "planned", d(6), 0, "",
         [("称量单雌吸血前后体重", {"样本": "30 只"}),
          ("计算吸血量并记录", {"指标": "mg/只"})], category="吸血量测定")
    return pid

def upsert_demo_user(con, username, name, password, role, email=""):
    u = user_by_name(con, username) or user_by_email(con, email)
    salt, h = make_password(password)
    email = normalize_email(email)
    if u:
        run(con, "UPDATE users SET username=?, name=?, role=?, pwd_hash=?, salt=?, active=1,"
                 " email=?, email_verified_at=?, terms_version=?, terms_at=?, age_confirmed=1 WHERE id=?",
            (username, name, role, h, salt, email, now_str(), TERMS_VERSION, now_str(), u["id"]))
        if role == "pi" and not one(con, "SELECT id FROM users WHERE is_owner=1"):
            run(con, "UPDATE users SET is_owner=1 WHERE id=?", (u["id"],))
        run(con, "DELETE FROM sessions WHERE user_id=?", (u["id"],))
        return u["id"]
    return create_user(con, username, name, password, role, email=email,
                       email_verified_at=now_str(), terms_version=TERMS_VERSION,
                       terms_at=now_str(), age_confirmed=1,
                       is_owner=1 if role == "pi" and not one(con, "SELECT id FROM users WHERE is_owner=1") else 0)

def wipe_data(con):
    """清空业务数据，保留账号 / 会话 / 邀请。照片文件也一起清掉。"""
    for r in rows(con, "SELECT file,thumb FROM media"):
        _remove_media_file(MEDIA_DIR, r["file"])
        _remove_media_file(MEDIA_DIR, r["thumb"])
    for t in ("media", "experiment_tags", "steps", "experiments", "goals", "phases", "projects",
              "template_steps", "templates"):
        con.execute("DELETE FROM " + t)
    try:
        con.execute("DELETE FROM sqlite_sequence WHERE name IN "
                    "('projects','phases','goals','experiments','steps','templates','template_steps')")
    except sqlite3.Error:
        pass
    con.commit()

def seed_demo(con):
    """多角色演示数据：1 导师 + 3 学生 + 若干课题（含一份同时下发给两人）。

    可反复执行（`python app.py --demo`）：清空业务数据，并把这些演示账号的密码
    重置为 labnote。真实部署里请只用 --reset。
    """
    wipe_data(con)
    # 旧版演示账号（pi / zhangsan / lisi）不属于真实数据，升级后一并清掉，避免演示库里混着两套账号
    run(con, "DELETE FROM users WHERE username IN ('pi','zhangsan','lisi')")
    pi_id = upsert_demo_user(con, "demo-pi", "示例导师", "labnote", "pi", "demo-pi@example.com")
    zs_id = upsert_demo_user(con, "demo-stu1", "学生甲", "labnote", "student", "demo-stu1@example.com")
    ls_id = upsert_demo_user(con, "demo-stu2", "学生乙", "labnote", "student", "demo-stu2@example.com")
    st3_id = upsert_demo_user(con, "demo-stu3", "学生丙", "labnote", "student", "demo-stu3@example.com")
    lid = ensure_pi_lab(con, pi_id, "示例课题组")
    run(con, "UPDATE users SET lab_id=? WHERE id IN (?,?,?,?)", (lid, pi_id, zs_id, ls_id, st3_id))

    today = date.today()
    d = lambda n: (today + timedelta(days=n)).isoformat()
    stamp = lambda n: (datetime.now() - timedelta(days=n)).strftime("%Y-%m-%d %H:%M:%S")
    # 技能/标签是每个账号自己的，不再组内共享：给两个演示学生各灌一份
    tz = seed_templates(con, -zs_id)
    seed_templates(con, -ls_id)
    seed_templates(con, -st3_id)
    seed_tags(con, -zs_id)
    seed_tags(con, -ls_id)
    seed_tags(con, -st3_id)

    # ---- 课题 1：张三自己建的（有完整实验明细） ----
    p1 = _project(con, "白纹伊蚊 CYP6 基因功能验证",
                  "分子克隆 · 蚊虫饲养 · 行为与生理，三条线并行推进",
                  owner_id=zs_id, code="AE-CYP6", updated_at=stamp(0))
    a1 = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                (p1, "分子实验", 1, "克隆、转化、酶切验证"))
    a2 = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                (p1, "蚊虫饲养", 2, "幼虫饲养、成蚊饲血"))
    a3 = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                (p1, "行为与生理", 3, "飞行能力、吸血量、存活率"))
    g1 = _goal(con, a1, "构建 pMD19-CYP6 克隆载体", "running", "", 1)
    g2 = _goal(con, a1, "构建 pCAMBIA1300-CYP6 表达载体", "planned", "", 2)
    _exp(con, a1, g1, "PCR 扩增 CYP6 片段", "done", d(-3), tz["pcr"], "PCR 扩增", TPL_PCR, done_n=4,
         results={1: "25 μL 体系，引物各 1 μL", 2: "条带单一，~1.2 kb",
                  3: "与预期大小一致", 4: "浓度 210 ng/μL"})
    _exp(con, a1, g1, "胶回收 PCR 产物", "done", d(-2), tz["gel"], "胶回收", TPL_GEL, done_n=4,
         results={1: "切胶干净", 2: "完全溶解", 3: "洗脱 30 μL", 4: "42 ng/μL"})
    _exp(con, a1, g1, "无缝克隆连接 pMD19-CYP6", "running", d(0), tz["gibson"],
         "无缝克隆（Gibson Assembly）", TPL_GIBSON, done_n=6,
         notes="前两次连接效率低，这次把插入片段量加到 60 ng。",
         results={1: "同源臂 22 bp，Tm 58.6℃", 2: "退火 60℃，条带单一", 3: "与预期一致",
                  4: "回收 42 ng/μL", 5: "37℃ 2 h 完全线性化", 6: "浓度 88 ng/μL"})
    _exp(con, a1, g1, "转化 DH5α", "planned", d(1), tz["transform"], "大肠杆菌转化", TPL_TRANSFORM)
    b1 = _goal(con, a2, "建立稳定幼虫种群（≥200 头/盒）", "done", d(-6), 1)
    b2 = _goal(con, a2, "获得第一批吸血成蚊", "running", "", 2)
    _exp(con, a2, b1, "幼虫换水投喂", "done", d(-10), 0, "", TPL_REAR[:2], done_n=2,
         results={1: "2% 饲料", 2: "两盒共 480 头"}, category="幼虫饲养换水")
    _exp(con, a2, b2, "幼虫换水投喂", "running", d(0), 0, "", TPL_REAR, done_n=1,
         notes="B 盒幼虫偏小，饲料减半。", results={1: "2% 饲料已配好"}, category="幼虫饲养换水")
    _exp(con, a2, b2, "成蚊饲血（第一批）", "planned", d(3), 0, "", TPL_BLOOD, category="成蚊饲血")
    c1 = _goal(con, a3, "完成飞行能力基线测试（30 只）", "running", "", 1)
    _goal(con, a3, "测定吸血量与存活率", "planned", "", 2)
    _exp(con, a3, c1, "飞行管校准（预实验）", "planned", d(0), 0, "",
         [("清点飞行管并编号 1–20", {"数量": "20"}),
          ("空管试跑，确认计时器与光源", {})], category="设备准备")
    _exp(con, a3, c1, "飞行能力测试（第一批）", "planned", d(4), 0, "", TPL_FLIGHT,
         category="飞行能力测试")

    # ---- 课题 2：李四自己建的 ----
    p2 = _project(con, "蚊虫饲养体系搭建", "把室内种群从「能养」做到「稳定」",
                  owner_id=ls_id, updated_at=stamp(1))
    m1 = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                (p2, "饲养条件", 1, "光照、温度、湿度、饲料"))
    m2 = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                (p2, "种群维持", 2, "传代、密度、死淘记录"))
    h1 = _goal(con, m1, "固定温湿度曲线（26±1℃，70% RH）", "done", d(-9), 1)
    h2 = _goal(con, m1, "配出可复现的幼虫饲料配方", "running", "", 2)
    h3 = _goal(con, m2, "连续传 5 代不掉种群", "planned", "", 1)
    _goal(con, m2, "建立每周死淘记录表", "planned", "", 2)
    _exp(con, m1, h1, "饲养间温湿度校准", "done", d(-9), 0, "",
         [("记录三天温湿度", {"温度": "26℃", "湿度": "70%"})], done_n=1,
         results={1: "波动 <2℃，可用"}, category="环境校准")
    _exp(con, m1, h2, "幼虫饲料配方 A/B 对比", "running", d(-1), 0, "", TPL_REAR[:2],
         done_n=1, notes="A 组 2% 饲料，B 组 3%。", results={1: "已配料"},
         category="饲料配方")
    _exp(con, m2, h3, "记录 F1 代化蛹率", "planned", d(2), 0, "",
         [("统计每盒化蛹数", {"样本": "3 盒"})], category="传代记录")

    # ---- 课题 3：导师一次下发给两个人，两份完全独立 ----
    origin = uuid.uuid4().hex[:12]
    at = stamp(3)
    desc3 = "先做表达谱，再上 RNAi。建议按「分子」「表型」两个模块推进。"
    p3a = _project(con, "CYP6 功能验证", desc3, owner_id=zs_id,
                   assigned_by=pi_id, assigned_at=at, origin_id=origin, updated_at=stamp(2))
    p3b = _project(con, "CYP6 功能验证", desc3, owner_id=ls_id,
                   assigned_by=pi_id, assigned_at=at, origin_id=origin, updated_at=at)
    # 张三那份自己加了模块和目标；李四那份还是空壳 —— 互不影响
    m = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
               (p3a, "分子", 1, "表达谱、克隆"))
    g = _goal(con, m, "克隆 CYP6 全长并测序", "running", "", 1)
    _exp(con, m, g, "CYP6 全长 PCR", "running", d(0), tz["pcr"], "PCR 扩增", TPL_PCR, done_n=2,
         results={1: "25 μL 体系", 2: "退火 58℃，条带单一"}, category="PCR 扩增")
    # ---- 第三位学生：个人空间内的一份通用示例课题 ----
    p4 = _project(con, "课题D", "示例课题说明（演示数据）", owner_id=st3_id,
                  code="P-D", updated_at=stamp(4))
    ph4 = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                 (p4, "模块A", 1, "示例模块说明"))
    g4 = _goal(con, ph4, "目标A", "running", "", 1)
    e4 = insert(con, "INSERT INTO experiments(phase_id,goal_id,name,status,planned_date,notes,"
                     "template_id,template_name,category) VALUES(?,?,?,?,?,?,?,?,?)",
                (ph4, g4, "实验一", "planned", d(2), "", 0, "", "常规实验"))
    insert(con, "INSERT INTO steps(experiment_id,seq,text,params) VALUES(?,?,?,?)",
           (e4, 1, "步骤一：准备实验材料", '{"参数A": "10 min"}'))
    insert(con, "INSERT INTO steps(experiment_id,seq,text,params) VALUES(?,?,?,?)",
           (e4, 2, "步骤二：执行实验操作", '{"参数B": "5"}'))
    # ---- 统一改成通用演示命名（示例数据，不出现真实课题/学科细节） ----
    def _cn(n):
        cn = "零一二三四五六七八九"
        if n <= 10:
            return "十" if n == 10 else cn[n]
        if n < 20:
            return "十" + cn[n - 10]
        a, b = divmod(n, 10)
        return cn[a] + "十" + (cn[b] if b else "")

    def _cap(n):
        s = ""
        while n > 0:
            n, r = divmod(n - 1, 26)
            s = chr(65 + r) + s
        return s

    for pid, letter in ((p1, "A"), (p2, "B"), (p3a, "C"), (p3b, "C")):
        run(con, "UPDATE projects SET name=?, code=?, desc=? WHERE id=?",
            ("课题" + letter, "P-" + letter, "示例课题说明（演示数据）", pid))
        phases = con.execute("SELECT id FROM phases WHERE project_id=? ORDER BY seq,id", (pid,)).fetchall()
        for i, ph in enumerate(phases, 1):
            run(con, "UPDATE phases SET name=?, desc='示例模块说明' WHERE id=?",
                ("模块" + _cap(i), ph[0]))
        goals = con.execute(
            "SELECT g.id FROM goals g JOIN phases ph ON ph.id=g.phase_id"
            " WHERE ph.project_id=? ORDER BY ph.seq,g.seq,g.id", (pid,)).fetchall()
        for i, g in enumerate(goals, 1):
            run(con, "UPDATE goals SET name=?, note='' WHERE id=?", ("目标" + _cap(i), g[0]))

    for uid in (zs_id, ls_id, st3_id):
        exps = con.execute(
            "SELECT e.id FROM experiments e JOIN phases ph ON ph.id=e.phase_id"
            " JOIN projects p ON p.id=ph.project_id WHERE p.owner_id=?"
            " ORDER BY e.planned_date,e.id", (uid,)).fetchall()
        for i, e in enumerate(exps, 1):
            run(con, "UPDATE experiments SET name=?, category='常规实验', notes='' WHERE id=?",
                ("实验" + _cn(i), e[0]))
            for seq, st in enumerate(con.execute(
                    "SELECT id FROM steps WHERE experiment_id=? ORDER BY seq,id", (e[0],)).fetchall(), 1):
                idx = (seq - 1) % 4
                text = ("步骤一：准备实验材料", "步骤二：执行实验操作",
                        "步骤三：观察并记录结果", "步骤四：整理与保存数据")[idx]
                params = ('{"参数A": "10 min", "参数B": "25"}', '{"参数C": "5", "参数D": "1.0"}',
                          '{"参数E": "30 s"}', "{}")[idx]
                run(con, "UPDATE steps SET text=?, params=?, result='' WHERE id=?", (text, params, st[0]))

        templates = con.execute("SELECT id FROM templates WHERE scope_id=? ORDER BY id", (-uid,)).fetchall()
        for i, t in enumerate(templates, 1):
            run(con, "UPDATE templates SET name=?, category='通用', desc='演示用技能（示例数据）' WHERE id=?",
                ("技能" + _cn(i), t[0]))
        tags = con.execute("SELECT id FROM tags WHERE scope_id=? ORDER BY id", (-uid,)).fetchall()
        for i, t in enumerate(tags, 1):
            run(con, "UPDATE tags SET name=? WHERE id=?", ("标签" + _cn(i), t[0]))

    for i, m in enumerate(con.execute("SELECT id FROM manuals ORDER BY id").fetchall(), 1):
        run(con, "UPDATE manuals SET title=?, brand='' WHERE id=?", ("说明书示例" + _cn(i), m[0]))

    return {"pi": pi_id, "zhangsan": zs_id, "lisi": ls_id, "wangwu": st3_id,
            "projects": [p1, p2, p3a, p3b, p4]}

# --------------------------------------------------------------------------
# 迁移与启动
# --------------------------------------------------------------------------

PROJECT_COLUMNS = [
    ("owner_id", "INTEGER DEFAULT 0"),
    ("assigned_by", "INTEGER DEFAULT 0"),
    ("assigned_at", "TEXT DEFAULT ''"),
    ("origin_id", "TEXT DEFAULT ''"),
    ("updated_at", "TEXT DEFAULT ''"),
]

def migrate(con):
    """建表 + 补列。幂等：重复启动不会报错、不会重复加列。返回本次新加的列。"""
    try:
        con.execute("PRAGMA journal_mode=WAL")   # 读写并发更稳：多线程下不再整库锁死
    except Exception:
        pass
    con.executescript(SCHEMA)
    have = {r["name"] for r in con.execute("PRAGMA table_info(projects)").fetchall()}
    added = []
    for name, ddl in PROJECT_COLUMNS:
        if name not in have:
            con.execute(f"ALTER TABLE projects ADD COLUMN {name} {ddl}")
            added.append(name)
    ecols = {r["name"] for r in con.execute("PRAGMA table_info(experiments)").fetchall()}
    if "sort" not in ecols:
        con.execute("ALTER TABLE experiments ADD COLUMN sort INTEGER DEFAULT 0")
        added.append("experiments.sort")
    ucols = {r["name"] for r in con.execute("PRAGMA table_info(users)").fetchall()}
    if "lab_id" not in ucols:
        con.execute("ALTER TABLE users ADD COLUMN lab_id INTEGER DEFAULT 0")
        added.append("users.lab_id")
    for name in ("consent_version", "consent_at"):
        if name not in ucols:
            con.execute(f"ALTER TABLE users ADD COLUMN {name} TEXT DEFAULT ''")
            added.append("users." + name)
    for name in ("email", "email_verified_at"):
        if name not in ucols:
            con.execute(f"ALTER TABLE users ADD COLUMN {name} TEXT DEFAULT ''")
            added.append("users." + name)
    for name in ("terms_version", "terms_at"):
        if name not in ucols:
            con.execute(f"ALTER TABLE users ADD COLUMN {name} TEXT DEFAULT ''")
            added.append("users." + name)
    if "age_confirmed" not in ucols:
        con.execute("ALTER TABLE users ADD COLUMN age_confirmed INTEGER NOT NULL DEFAULT 0")
        added.append("users.age_confirmed")
    if "is_owner" not in ucols:
        con.execute("ALTER TABLE users ADD COLUMN is_owner INTEGER NOT NULL DEFAULT 0")
        added.append("users.is_owner")
    if not one(con, "SELECT id FROM users WHERE is_owner=1 LIMIT 1"):
        # 旧库/演示库：最早创建的账号视为部署者，可配置服务器级发件邮箱
        first = one(con, "SELECT id FROM users ORDER BY id LIMIT 1")
        if first:
            run(con, "UPDATE users SET is_owner=1 WHERE id=?", (first["id"],))
    # 老版本“邮箱注册”的账号是 username=email，回填为已验证邮箱
    for r in rows(con, "SELECT id,username,created,email FROM users"):
        cur = (r["username"] or "").strip().lower()
        if not r["email"] and EMAIL_RE.match(cur):
            run(con, "UPDATE users SET email=?, email_verified_at=? WHERE id=?",
                (cur, r["created"] or now_str(), r["id"]))
    try:
        con.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_users_email "
                    "ON users(email COLLATE NOCASE) WHERE email<>'' AND email IS NOT NULL")
    except sqlite3.IntegrityError:
        print("  ! 存在重复邮箱，暂未建立唯一索引，请运行数据检查")
    mcols = {r["name"] for r in con.execute("PRAGMA table_info(manuals)").fetchall()}
    for name in ("ai_json", "ai_at", "tr_json", "tr_at"):
        if name not in mcols:
            con.execute(f"ALTER TABLE manuals ADD COLUMN {name} TEXT DEFAULT ''")
            added.append("manuals." + name)
    # 资料库隔离：课题组共用 scope_id=labs.id；个人空间 scope_id=-users.id
    for table in ("templates", "tags", "manuals"):
        cols = {r["name"] for r in con.execute(f"PRAGMA table_info({table})").fetchall()}
        if "scope_id" not in cols:
            con.execute(f"ALTER TABLE {table} ADD COLUMN scope_id INTEGER DEFAULT 0")
            added.append(table + ".scope_id")
    # 邮箱验证码 + 登录审计（自助注册用）
    con.executescript("""
        CREATE TABLE IF NOT EXISTS labs(
            id       INTEGER PRIMARY KEY AUTOINCREMENT,
            name     TEXT NOT NULL,
            owner_id INTEGER NOT NULL,
            created  TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS user_ai(
            user_id       INTEGER PRIMARY KEY,
            mode          TEXT DEFAULT '',
            api_base      TEXT DEFAULT '',
            api_key       TEXT DEFAULT '',
            model         TEXT DEFAULT '',
            ollama_base   TEXT DEFAULT '',
            ollama_model  TEXT DEFAULT '',
            ai_consent_at TEXT DEFAULT '',
            updated       TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS email_codes(
            email     TEXT PRIMARY KEY,
            code_hash TEXT NOT NULL,
            expires   TEXT NOT NULL,
            tries     INTEGER DEFAULT 0,
            sent_at   TEXT NOT NULL,
            ip        TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS account_codes(
            email     TEXT NOT NULL,
            purpose   TEXT NOT NULL,
            user_id   INTEGER DEFAULT 0,
            code_hash TEXT NOT NULL,
            expires   TEXT NOT NULL,
            tries     INTEGER DEFAULT 0,
            sent_at   TEXT NOT NULL,
            ip        TEXT DEFAULT '',
            PRIMARY KEY(email, purpose)
        );
        CREATE TABLE IF NOT EXISTS auth_log(
            id   INTEGER PRIMARY KEY AUTOINCREMENT,
            at   TEXT NOT NULL,
            kind TEXT NOT NULL,
            who  TEXT DEFAULT '',
            ip   TEXT DEFAULT '',
            ok   INTEGER DEFAULT 1,
            note TEXT DEFAULT ''
        );
    """)
    acols = {r["name"] for r in con.execute("PRAGMA table_info(user_ai)").fetchall()}
    if "ai_consent_at" not in acols:
        con.execute("ALTER TABLE user_ai ADD COLUMN ai_consent_at TEXT DEFAULT ''")
        added.append("user_ai.ai_consent_at")
    con.commit()
    return added

def adopt_legacy(con, pi_id):
    """老数据（owner_id=0）全部划给导师账号；updated_at 回填为原 created。幂等。"""
    run(con, "UPDATE projects SET owner_id=? WHERE owner_id=0 OR owner_id IS NULL", (pi_id,))
    run(con, "UPDATE projects SET updated_at=created WHERE updated_at='' OR updated_at IS NULL")

def database_dir():
    return os.path.dirname(os.path.abspath(DB_PATH))

def ensure_pi_lab(con, pi_id, pi_name=""):
    """保证导师有一个课题组，返回 labs.id。幂等。"""
    pi = one(con, "SELECT id,name,lab_id FROM users WHERE id=?", (pi_id,))
    if not pi:
        return 0
    if pi["lab_id"]:
        return int(pi["lab_id"])
    lab = one(con, "SELECT id FROM labs WHERE owner_id=? ORDER BY id LIMIT 1", (pi_id,))
    if lab:
        lid = lab["id"]
    else:
        lid = insert(con, "INSERT INTO labs(name,owner_id,created) VALUES(?,?,?)",
                     ((pi_name or pi["name"] or "导师") + "的课题组", pi_id, now_str()))
    run(con, "UPDATE users SET lab_id=? WHERE id=?", (lid, pi_id))
    return lid


def migrate_library_scope(con):
    """把旧版全局资料库分到具体作用域。

    - 说明书：scope_id > 0 是课题组（labs.id），组内共用；< 0 是个人空间（-users.id）。
    - 技能/标签：一律 scope_id = -users.id，每个账号自己一份。
    - 旧数据：说明书按 uploaded_by 归属；技能/标签归第一个导师，避免升级后继续全组可见。
    幂等：只处理 0/正数旧值。
    """
    try:
        pi = one(con, "SELECT id,name,lab_id FROM users WHERE role='pi' ORDER BY id LIMIT 1")
        if not pi:
            return
        pi_scope = ensure_pi_lab(con, pi["id"], pi["name"])
        for m in rows(con, "SELECT id,uploaded_by FROM manuals WHERE scope_id=0 OR scope_id IS NULL"):
            sc = pi_scope
            up = one(con, "SELECT id,lab_id FROM users WHERE id=?", (m["uploaded_by"],)) if m["uploaded_by"] else None
            if up:
                sc = int(up["lab_id"] or 0) or -int(up["id"])
            run(con, "UPDATE manuals SET scope_id=? WHERE id=?", (sc, m["id"]))
        # 技能/标签改为「每个账号自己一份」：旧版全局/组内共享数据归第一个导师，
        # 避免升级后突然对全组可见；之后新建的技能/标签都写 scope_id=-users.id。
        run(con, "UPDATE templates SET scope_id=? WHERE scope_id>=0 OR scope_id IS NULL", (-int(pi["id"]),))
        run(con, "UPDATE tags SET scope_id=? WHERE scope_id>=0 OR scope_id IS NULL", (-int(pi["id"]),))
    except Exception:
        pass


def migrate_labs(con):
    """首次升级：给已有导师建一个课题组，把原来的学生归进去；邮箱自注册的留在个人空间。

    幂等：只要已经有组就跳过。
    """
    try:
        if one(con, "SELECT id FROM labs LIMIT 1"):
            return
        pi = one(con, "SELECT id,name FROM users WHERE role='pi' ORDER BY id LIMIT 1")
        if not pi:
            return
        lid = insert(con, "INSERT INTO labs(name,owner_id,created) VALUES(?,?,?)",
                     ((pi["name"] or "导师") + "的课题组", pi["id"], now_str()))
        run(con, "UPDATE users SET lab_id=? WHERE id=?", (lid, pi["id"]))
        # 老学生：用户名像邮箱的（自助注册）留在个人空间，其它归组
        for u in rows(con, "SELECT id,username FROM users WHERE role='student'"):
            if "@" not in (u["username"] or ""):
                run(con, "UPDATE users SET lab_id=? WHERE id=?", (lid, u["id"]))
    except Exception:
        pass


def lab_name(con, lid):
    if not lid:
        return ""
    r = one(con, "SELECT name FROM labs WHERE id=?", (lid,))
    return r["name"] if r else ""


def migrate_ai_to_owner(con):
    """老版本的 AI 配置是全局的。升级后把它搬到第一个导师账号名下，服务器默认清空：
    这样学生不会被默认借用别人的 Key，导师原来配好的也照常能用。幂等。"""
    try:
        if one(con, "SELECT user_id FROM user_ai LIMIT 1"):
            return
        pi = one(con, "SELECT id FROM users WHERE role='pi' ORDER BY id LIMIT 1")
        if not pi:
            return
        cfg = load_cfg()
        if cfg.get("mode", "off") == "off" and not cfg.get("api_key"):
            return
        save_user_ai(con, pi["id"], {
            "mode": cfg.get("mode", "off"),
            "api_base": cfg.get("api_base", ""),
            "api_key": cfg.get("api_key", ""),
            "model": cfg.get("model", ""),
            "ollama_base": cfg.get("ollama_base", ""),
            "ollama_model": cfg.get("ollama_model", ""),
        })
        cfg["mode"] = "off"
        cfg["api_key"] = ""
        cfg["model"] = ""
        cfg["ollama_model"] = ""
        save_cfg(cfg)
    except Exception:
        pass


def migrate_secrets(con):
    """把旧版明文 API Key / SMTP 授权码加密；幂等。"""
    try:
        if os.path.exists(CONFIG_PATH):
            with open(CONFIG_PATH, encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                changed = False
                for k in ("api_key", "smtp_pass"):
                    v = data.get(k) or ""
                    if v and not str(v).startswith(_SECRET_PREFIX):
                        data[k] = encrypt_secret(v)
                        changed = True
                if changed:
                    os.makedirs(DATA_DIR, exist_ok=True)
                    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                        json.dump(data, f, ensure_ascii=False, indent=2)
                    secure_file(CONFIG_PATH)
    except Exception:
        pass
    try:
        for r in rows(con, "SELECT user_id,api_key FROM user_ai WHERE api_key<>''"):
            if r["api_key"] and not str(r["api_key"]).startswith(_SECRET_PREFIX):
                run(con, "UPDATE user_ai SET api_key=? WHERE user_id=?",
                    (encrypt_secret(r["api_key"]), r["user_id"]))
    except Exception:
        pass


def init_schema():
    d = database_dir()
    if d:
        os.makedirs(d, exist_ok=True)
    con = db()
    try:
        added = migrate(con)
        migrate_labs(con)
        migrate_library_scope(con)
        migrate_ai_to_owner(con)
        migrate_secrets(con)
        return added
    finally:
        con.close()

def _new_personal_project(con, uid):
    """给新学生建一个个人课题，避免第一次登录是空白页。"""
    pid = insert(con, "INSERT INTO projects(name,code,desc,owner_id,assigned_by,assigned_at,"
                       "origin_id,updated_at) VALUES(?,?,?,?,?,?,?,?)",
                 ("我的实验", "", "自己的第一个课题，可以改名或删掉", uid, 0, "",
                  uuid.uuid4().hex[:12], now_str()))
    touch_project(con, pid)
    return pid


def _read_new_account(con, need_role):
    """终端交互读取一个邮箱账号的信息。返回 (role,email,name,pwd) 或 None。"""
    role = "student"
    if need_role:
        print("  账号类型：")
        print("    1) 导师（课题组负责人，可以下发课题、查看课题组进度）")
        print("    2) 学生（个人空间；也可在以后接受导师邀请加入课题组）")
        while True:
            try:
                sel = input("  请选择 1 / 2 [默认 2]：").strip() or "2"
            except (EOFError, KeyboardInterrupt):
                return None
            if sel in ("1", "2"):
                role = "pi" if sel == "1" else "student"
                break
            print("  ✗ 请输入 1 或 2")
    for _ in range(20):
        try:
            email = normalize_email(input("  邮箱（将作为登录账号和找回密码凭证）："))
            name = input("  显示名（如：王老师 / 张三）：").strip() or email.split("@")[0]
            pwd = read_pwd("  密码（至少 6 位）：")
            pwd2 = read_pwd("  再输一遍：")
        except (EOFError, KeyboardInterrupt):
            return None
        if not EMAIL_RE.match(email):
            print("  ✗ 邮箱格式不对")
            continue
        if email_taken(con, email):
            print("  ✗ 这个邮箱已经有账号了")
            continue
        err = validate_password(pwd)
        if err:
            print("  ✗ " + err)
            continue
        if pwd != pwd2:
            print("  ✗ 两次密码不一致")
            continue
        return role, email, name, pwd
    return None


def bootstrap_first_account_cli():
    """首次启动（users 表为空）时创建第一个账号：导师或学生二选一。

    学生账号不依赖导师，进入个人空间；导师账号负责课题组管理。
    不开放网页端首账号注册，避免服务一开在局域网/公网里被抢注。
    """
    print("\n  首次启动：创建第一个账号（导师或学生，二选一）。")
    print("  之后学生可用邮箱自助注册；导师账号只能由服务器管理员在本机创建。")
    print("  如果还没配置 SMTP，账号会先建成“邮箱未验证”，配好后在设置里验证。\n")
    con = db()
    try:
        got = _read_new_account(con, need_role=True)
        if not got:
            print("\n  没有创建账号，退出。\n")
            raise SystemExit(1)
        role, email, name, pwd = got
        uid = create_user(con, email, name, pwd, role, email=email,
                          consent_version=PRIVACY_VERSION, consent_at=now_str(),
                          is_owner=1)
        if role == "pi":
            lid = ensure_pi_lab(con, uid, name)
            run(con, "UPDATE users SET lab_id=? WHERE id=?", (lid, uid))
            print(f"\n  ✓ 导师账号已建立：{email}")
        else:
            _new_personal_project(con, uid)
            print(f"\n  ✓ 学生账号已建立：{email}")
        print("  邮箱验证：登录后到「设置 → 账号邮箱」发送验证码；"
              "未验证前不能使用邮箱找回密码。")
        con.commit()
    finally:
        con.close()


def cli_create_pi():
    """已有学生、还没有导师时，由服务器管理员在本机创建一个导师账号。"""
    con = db()
    try:
        if one(con, "SELECT id FROM users WHERE role='pi' LIMIT 1"):
            print("  ✗ 这个部署已经有导师账号了；一个部署只能有一个导师。")
            return 1
        got = _read_new_account(con, need_role=False)
        if not got:
            return 1
        _, email, name, pwd = got
        uid = create_user(con, email, name, pwd, "pi", email=email,
                          consent_version=PRIVACY_VERSION, consent_at=now_str(),
                          terms_version=TERMS_VERSION, terms_at=now_str(), age_confirmed=1,
                          is_owner=1 if not one(con, "SELECT id FROM users WHERE is_owner=1") else 0)
        lid = ensure_pi_lab(con, uid, name)
        run(con, "UPDATE users SET lab_id=? WHERE id=?", (lid, uid))
        con.commit()
        print(f"\n  ✓ 导师账号已建立：{email}")
        return 0
    finally:
        con.close()


def cli_create_account():
    """本机/离线模式：管理员手动创建一个学生账号（不依赖 SMTP）。"""
    con = db()
    try:
        got = _read_new_account(con, need_role=False)
        if not got:
            return 1
        _, email, name, pwd = got
        uid = create_user(con, email, name, pwd, "student", email=email,
                          consent_version=PRIVACY_VERSION, consent_at=now_str(),
                          terms_version=TERMS_VERSION, terms_at=now_str(), age_confirmed=1)
        _new_personal_project(con, uid)
        con.commit()
        print(f"\n  ✓ 学生账号已建立：{email}")
        return 0
    finally:
        con.close()


def cli_reset_password(login):
    con = db()
    try:
        u = user_by_login(con, login)
        if not u:
            print(f"  ✗ 没有这个账号：{login}")
            return 1
        try:
            pwd = read_pwd("  新密码（至少 6 位）：")
            pwd2 = read_pwd("  再输一遍：")
        except (EOFError, KeyboardInterrupt):
            print("\n  已取消")
            return 1
        err = validate_password(pwd)
        if err or pwd != pwd2:
            print("  ✗ " + (err or "两次密码不一致"))
            return 1
        salt, h = make_password(pwd)
        run(con, "UPDATE users SET pwd_hash=?, salt=? WHERE id=?", (h, salt, u["id"]))
        run(con, "DELETE FROM sessions WHERE user_id=?", (u["id"],))
        print(f"  ✓ {login} 的密码已重置，旧会话全部失效")
        return 0
    finally:
        con.close()

# 预设标签：新库里先放几个常用的，用户可改可删
STARTER_TAGS = [
    ("CYP6", "gene", ["CYP6A1", "细胞色素 P450 CYP6"]),
    ("pMD19-CYP6", "plasmid", ["pMD19"]),
    ("pCAMBIA1300-CYP6", "plasmid", []),
    ("DH5α", "strain", ["DH5a"]),
    ("白纹伊蚊", "species", ["Aedes albopictus"]),
    ("LB 培养基", "reagent", ["LB"]),
]

def seed_tags(con, scope_id=0):
    if one(con, "SELECT id FROM tags WHERE scope_id=?", (scope_id,)):
        return 0
    for name, kind, aliases in STARTER_TAGS:
        insert(con, "INSERT INTO tags(name,kind,aliases,scope_id) VALUES(?,?,?,?)",
               (name, kind, dump_aliases(aliases), scope_id))
    return len(STARTER_TAGS)

def ensure_db(reset=False, demo=False, ask=True):
    init_schema()
    con = db()
    try:
        # 只有全新库才灌示例标签/说明书；已经用起来的库重启时不补，
        # 否则用户删掉的示例数据会被"复活"。
        fresh = not one(con, "SELECT id FROM users LIMIT 1")
        if fresh or demo:
            seed_tags(con)
            seed_manuals(con)
        if demo:
            seed_demo(con)
            migrate_library_scope(con)
            return
        if not one(con, "SELECT id FROM users LIMIT 1"):
            con.close()
            if os.environ.get("LABNOTE_WEB_SETUP") == "1":
                # 桌面启动器：不阻塞终端创建账号，先启动服务，由本机设置窗口调用 /api/bootstrap
                con = db()
            elif not ask:
                print("  ✗ 还没有账号，先运行一次 python app.py 创建第一个账号")
                raise SystemExit(1)
            else:
                bootstrap_first_account_cli()
                con = db()
        if reset:
            wipe_data(con)
            seed(con)
        # 全新安装不灌演示数据：导师是只读的，删不掉自己名下的示例课题。
        # 需要演示数据请显式运行 python app.py --demo
        pi = one(con, "SELECT * FROM users WHERE role='pi' ORDER BY id LIMIT 1")
        if pi:
            adopt_legacy(con, pi["id"])
        migrate_library_scope(con)
    finally:
        try:
            con.close()
        except Exception:
            pass

# --------------------------------------------------------------------------
# 查询
# --------------------------------------------------------------------------

# --------------------------------------------------------------------------
# 组会 PPT
# --------------------------------------------------------------------------

REPORT_MAX_GROUPS = 10          # 最多几个"实验"页（同类实验会合并）


def report_range(scope, frm="", to=""):
    """把 scope 换算成闭区间 (start, end) 的 date。all 返回 (None, None)。"""
    today = date.today()
    if scope == "week":
        start = today - timedelta(days=today.weekday())
        return start, start + timedelta(days=6)
    if scope == "lastweek":
        start = today - timedelta(days=today.weekday() + 7)
        return start, start + timedelta(days=6)
    if scope == "month":
        return today - timedelta(days=29), today
    if scope == "custom":
        def _d(x, fallback):
            try:
                return date.fromisoformat(str(x))
            except Exception:
                return fallback
        s1 = _d(frm, today - timedelta(days=6))
        s2 = _d(to, today)
        if s1 > s2:
            s1, s2 = s2, s1
        return s1, s2
    return None, None


def _range_text(start, end):
    if not start or not end:
        return "全部实验"
    if start == end:
        return start.isoformat()
    return "%s ~ %s" % (start.isoformat(), end.isoformat())


def _clip(text, n):
    text = re.sub(r"\s+", " ", str(text or "")).strip()
    return text if len(text) <= n else text[: n - 1] + "…"


def _step_line(st):
    params = load_params(st["params"]) if st["params"] else {}
    tail = "；".join("%s=%s" % (k, v) for k, v in params.items())
    line = (st["text"] or "").strip()
    return (line + (" ｜ " + tail if tail else "")).strip()


def collect_report_data(con, uid, start, end):
    """按时间范围把这个学生的实验按"实验名"合并成若干组。"""
    sql = """SELECT e.*, ph.name AS module, g.name AS goal, p.name AS project
             FROM experiments e
             JOIN phases ph ON ph.id=e.phase_id
             JOIN projects p ON p.id=ph.project_id
             LEFT JOIN goals g ON g.id=e.goal_id
             WHERE p.owner_id=? """
    args = [uid]
    if start and end:
        sql += " AND e.planned_date BETWEEN ? AND ? "
        args += [start.isoformat(), end.isoformat()]
    sql += " ORDER BY e.planned_date, e.id"
    exps = rows(con, sql, tuple(args))

    groups = {}
    for e in exps:
        key = (e["name"] or "").strip() or "未命名实验"
        g = groups.setdefault(key, {"name": key, "items": []})
        g["items"].append(e)
    out = []
    for g in groups.values():
        items = g["items"]
        latest = items[-1]
        dates = sorted({i["planned_date"] for i in items if i["planned_date"]})
        failed = sum(1 for i in items if i["status"] == "failed")
        steps = rows(con, "SELECT * FROM steps WHERE experiment_id=? ORDER BY seq,id", (latest["id"],))
        bullets = [_step_line(st) for st in steps if (st["text"] or "").strip()]
        notes = next((i["notes"] for i in reversed(items) if (i["notes"] or "").strip()), "")
        media = rows(con, "SELECT id,kind,file,w,h,caption FROM media "
                           "WHERE experiment_id=? AND kind='photo' ORDER BY id", (latest["id"],))
        out.append({
            "name": g["name"],
            "count": len(items),
            "failed": failed,
            "dates": dates,
            "module": latest["module"] or "",
            "goal": latest["goal"] or "",
            "bullets": bullets,
            "notes": notes,
            "media": media,
        })
    out.sort(key=lambda g: (g["dates"][-1] if g["dates"] else ""), reverse=True)
    return exps, out


def build_report_pptx(con, u, scope="week", frm="", to="", photos=True):
    """返回 (bytes, filename)。"""
    if pptxgen is None:
        raise RuntimeError("PPT 生成器缺失（pptxgen.py）")
    start, end = report_range(scope, frm, to)
    exps, groups = collect_report_data(con, u["id"], start, end)
    rng = _range_text(start, end)
    if not exps:
        raise RuntimeError("这个时间范围里还没有实验，先记几次再来生成")

    total = len(exps)
    failed = sum(1 for e in exps if e["status"] == "failed")
    modules = sorted({g["module"] for g in groups if g["module"]})
    done_goals = sorted({g["goal"] for g in groups if g["goal"]})
    slides = []
    lab = lab_name(con, (u["lab_id"] if "lab_id" in u.keys() else 0) or 0)
    slides.append({"kind": "cover", "title": "组会汇报", "sub": rng,
                   "meta": ["汇报人：" + (u["name"] or u["username"]),
                            "课题组：" + (lab or "个人空间"),
                            "LabNote · 自动生成"]})
    overview = ["本期共 %d 次实验，合并为 %d 类，涉及 %d 个模块"
                % (total, len(groups), len(modules)),
                "成功 %d 次 · 失败 %d 次" % (total - failed, failed)]
    if modules:
        overview.append("模块：" + "、".join(modules))
    if done_goals:
        overview.append("涉及目标：" + "、".join(done_goals[:6]))
    slides.append({"kind": "bullets", "title": "本期概览", "sub": rng, "bullets": overview})

    extra = 0
    for g in groups:
        if len(slides) - 2 >= REPORT_MAX_GROUPS:
            extra += 1
            continue
        dates = g["dates"]
        sub = " · ".join(x for x in [
            (dates[-1] if dates else ""),
            g["module"],
            g["goal"],
            ("做过 %d 次" % g["count"]) if g["count"] > 1 else "",
            ("其中失败 %d 次" % g["failed"]) if g["failed"] else "",
        ] if x)
        bullets = list(g["bullets"])[:8]
        if g["notes"].strip():
            bullets.append("本次记录：" + _clip(g["notes"], 90))
        if not bullets:
            bullets = ["（这次实验没有写步骤）"]
        slides.append({"kind": "bullets", "title": g["name"], "sub": sub, "bullets": bullets})

    if photos:
        used = 0
        for g in groups:
            if used >= 6:
                break
            for m in g["media"][:1]:
                fp = os.path.join(MEDIA_DIR, os.path.basename(m["file"]))
                if not os.path.isfile(fp):
                    continue
                try:
                    with open(fp, "rb") as f:
                        data = f.read()
                except OSError:
                    continue
                if len(data) > 8 * 1024 * 1024:
                    continue
                slides.append({"kind": "photo", "title": "结果照片 · " + g["name"],
                               "sub": (g["dates"][-1] if g["dates"] else ""),
                               "bullets": [],
                               "image": data,
                               "ext": os.path.splitext(fp)[1].lstrip(".").lower(),
                               "img_w": m["w"] or 4, "img_h": m["h"] or 3})
                used += 1
                break

    if extra:
        rest = [g["name"] for g in groups[REPORT_MAX_GROUPS:]]
        slides.append({"kind": "bullets", "title": "其余实验",
                       "sub": "太多了，组会上口述即可",
                       "bullets": [_clip(n, 60) for n in rest[:12]]})

    data = pptxgen.build(slides, title="组会汇报 " + rng, author=u["name"] or u["username"])
    fname = "组会汇报_%s.pptx" % (end.isoformat() if end else date.today().isoformat())
    return data, fname


def build_state(u):
    """学生视图：只返回 owner_id 是自己的课题及其子树。导师不走这个接口。
    技能/标签/说明书按 scope_id 隔离：组内共用，个人空间只有本人可见。"""
    owner_id = u["id"]
    con = db()
    projects = rows(con, "SELECT * FROM projects WHERE owner_id=? ORDER BY id", (owner_id,))
    for p in projects:
        p["phases"] = rows(con, "SELECT * FROM phases WHERE project_id=? ORDER BY seq,id", (p["id"],))
        g_done = g_total = 0
        for ph in p["phases"]:
            ph["goals"] = rows(con, "SELECT * FROM goals WHERE phase_id=? ORDER BY seq,id", (ph["id"],))
            for g in ph["goals"]:
                g["experiments"] = rows(con, "SELECT * FROM experiments WHERE goal_id=? ORDER BY planned_date, CASE WHEN sort=0 THEN 1 ELSE 0 END, sort, id", (g["id"],))
                for e in g["experiments"]:
                    e["steps"] = rows(con, "SELECT * FROM steps WHERE experiment_id=? ORDER BY seq,id", (e["id"],))
                    for s in e["steps"]:
                        s["params"] = load_params(s["params"])
                    e["media"] = media_for(con, e["id"])
                    e["tags"] = tags_of(con, e["id"], u)
                    e["total"] = len(e["steps"])
                    e["done"] = sum(1 for s in e["steps"] if s["status"] == "done")
            ph["loose"] = rows(con, "SELECT * FROM experiments WHERE phase_id=? AND goal_id=0 ORDER BY planned_date, CASE WHEN sort=0 THEN 1 ELSE 0 END, sort, id", (ph["id"],))
            for e in ph["loose"]:
                e["steps"] = rows(con, "SELECT * FROM steps WHERE experiment_id=? ORDER BY seq,id", (e["id"],))
                for s in e["steps"]:
                    s["params"] = load_params(s["params"])
                e["media"] = media_for(con, e["id"])
                e["tags"] = tags_of(con, e["id"], u)
                e["total"] = len(e["steps"])
                e["done"] = sum(1 for s in e["steps"] if s["status"] == "done")
            ph["goals_total"] = len(ph["goals"])
            ph["goals_done"] = sum(1 for g in ph["goals"] if g["status"] == "done")
            g_done += ph["goals_done"]
            g_total += ph["goals_total"]
        p["goals_done"], p["goals_total"] = g_done, g_total

    tsc, tsa = personal_scope_sql(u)
    templates = rows(con, f"SELECT * FROM templates WHERE {tsc} ORDER BY uses DESC, id DESC", tsa)
    for t in templates:
        t["steps"] = rows(con, "SELECT * FROM template_steps WHERE template_id=? ORDER BY seq,id", (t["id"],))
        for s in t["steps"]:
            s["params"] = load_params(s["params"])

    stats = {
        "goals": sum(p["goals_total"] for p in projects),
        "goals_done": sum(p["goals_done"] for p in projects),
        "experiments": one(con, """SELECT COUNT(*) c FROM experiments e
                                   JOIN phases ph ON ph.id=e.phase_id
                                   JOIN projects p ON p.id=ph.project_id
                                   WHERE p.owner_id=?""", (owner_id,))["c"],
        "templates": len(templates),
    }
    tags = all_tags(con, u)
    con.close()
    return {"projects": projects, "templates": templates, "tags": tags,
            "stats": stats, "today": date.today().isoformat()}

# --------------------------------------------------------------------------
# 导师总览（只出框架与进度，绝不出实验 / 步骤）
# --------------------------------------------------------------------------

def _project_module_stats(con, project_id):
    """模块进度 = 该模块下 status='done' 的目标数 / 目标总数。"""
    mods = []
    g_done = g_total = 0
    for ph in rows(con, "SELECT id,name,seq FROM phases WHERE project_id=? ORDER BY seq,id", (project_id,)):
        goals = rows(con, "SELECT status FROM goals WHERE phase_id=?", (ph["id"],))
        done = sum(1 for g in goals if g["status"] == "done")
        mods.append({"id": ph["id"], "name": ph["name"], "done": done, "total": len(goals)})
        g_done += done
        g_total += len(goals)
    return mods, g_done, g_total

def _updated_at(p):
    return (p.get("updated_at") or p.get("created") or "")[:16]

def overview(lab_id=0):
    """本组总览：只列本组学生的课题（个人空间的学生不在里面）。"""
    con = db()
    try:
        students = rows(con, "SELECT id,name,username,active FROM users "
                             "WHERE role='student' AND lab_id=? ORDER BY id", (lab_id,))
        projects = rows(con, """SELECT p.*, u.name AS owner, COALESCE(u.active,1) AS owner_active
                                FROM projects p JOIN users u ON u.id=p.owner_id
                                WHERE u.lab_id=?
                                ORDER BY p.updated_at DESC, p.id DESC""", (lab_id,))
        out = []
        for p in projects:
            mods, gd, gt = _project_module_stats(con, p["id"])
            out.append({
                "id": p["id"], "name": p["name"], "desc": p["desc"],
                "owner_id": p["owner_id"], "owner": p["owner"] or "",
                "owner_active": p["owner_active"],
                "assigned_by": p["assigned_by"], "origin_id": p["origin_id"] or "",
                "modules": mods, "goals_done": gd, "goals_total": gt,
                "updated_at": _updated_at(p),
            })
        return {"students": students, "projects": out, "today": date.today().isoformat()}
    finally:
        con.close()

def overview_project(pid):
    """单个课题的模块 + 目标（只读弹层用）。响应里没有任何 experiments / steps。"""
    con = db()
    try:
        p = one(con, """SELECT p.*, u.name AS owner FROM projects p
                        LEFT JOIN users u ON u.id=p.owner_id WHERE p.id=?""", (pid,))
        if not p:
            return None
        mods = []
        g_done = g_total = 0
        for ph in rows(con, "SELECT id,name,seq,desc FROM phases WHERE project_id=? ORDER BY seq,id", (pid,)):
            goals = rows(con, "SELECT id,name,status,done_date FROM goals WHERE phase_id=? ORDER BY seq,id",
                         (ph["id"],))
            done = sum(1 for g in goals if g["status"] == "done")
            mods.append({"id": ph["id"], "name": ph["name"], "desc": ph["desc"], "seq": ph["seq"],
                         "goals": goals, "done": done, "total": len(goals)})
            g_done += done
            g_total += len(goals)
        return {"id": p["id"], "name": p["name"], "code": p["code"], "desc": p["desc"],
                "owner": p["owner"] or "", "owner_id": p["owner_id"],
                "assigned_by": p["assigned_by"], "assigned_at": p["assigned_at"],
                "origin_id": p["origin_id"] or "",
                "modules": mods, "goals_done": g_done, "goals_total": g_total,
                "updated_at": _updated_at(p)}
    finally:
        con.close()

def members(lab_id=0):
    con = db()
    try:
        out = rows(con, "SELECT id,username,name,role,active,created,lab_id FROM users "
                        "WHERE role='student' AND lab_id=? ORDER BY active DESC, id", (lab_id,))
        for s in out:
            s["projects"] = one(con, "SELECT COUNT(*) c FROM projects WHERE owner_id=?", (s["id"],))["c"]
        return {"students": out}
    finally:
        con.close()

def search(q, owner_id, outcome="", u=None):
    q = (q or "").strip()
    tsc, tsa = personal_scope_sql(u, "t") if u else ("1=1", ())
    psc, psa = personal_scope_sql(u) if u else ("1=1", ())
    msc, msa = scope_sql(u) if u else ("1=1", ())
    tag_only = q.startswith("#")
    if tag_only:
        q = q[1:].strip()
    # 成功 / 失败筛选：只有"失败"是显式标记的，其余都算成功
    oc = ""
    if outcome == "fail":
        oc = " AND e.status='failed'"
    elif outcome == "ok":
        oc = " AND e.status<>'failed'"
    own = "JOIN phases ph ON ph.id=e.phase_id JOIN projects p ON p.id=ph.project_id WHERE p.owner_id=?"
    if not q:
        # 没输入关键词但选了成功/失败：直接列出这一类实验
        if outcome in ("ok", "fail"):
            con = db()
            out = []
            for r in rows(con, "SELECT e.id,e.name,e.status,e.planned_date FROM experiments e " + own +
                          oc + " ORDER BY e.planned_date DESC LIMIT 60", (owner_id,)):
                out.append({"kind": "实验", "id": r["id"], "title": r["name"],
                            "sub": "失败" if r["status"] == "failed" else "",
                            "date": r["planned_date"]})
            con.close()
            return {"q": "", "outcome": outcome, "hits": out}
        return {"q": q, "hits": []}
    like = "%" + q + "%"
    con = db()
    hits = []
    own = "JOIN phases ph ON ph.id=e.phase_id JOIN projects p ON p.id=ph.project_id WHERE p.owner_id=?"

    if tag_only:
        hits = _tag_hits(con, q, owner_id, oc, u)
        con.close()
        return {"q": "#" + q, "tag": q, "hits": hits}

    day = _date_hint(q)
    if day:
        for r in rows(con, "SELECT e.id,e.name,e.status,e.planned_date FROM experiments e " + own +
                      " AND e.planned_date=?" + oc + " ORDER BY e.id", (owner_id, day)):
            hits.append({"kind": "当天", "id": r["id"], "title": r["name"],
                         "sub": r["status"], "date": r["planned_date"]})

    for r in rows(con, "SELECT e.id,e.name,e.status,e.planned_date FROM experiments e " + own +
                  " AND e.name LIKE ?" + oc + " ORDER BY e.planned_date DESC LIMIT 20", (owner_id, like)):
        hits.append({"kind": "实验", "id": r["id"], "title": r["name"],
                     "sub": "失败" if r["status"] == "failed" else "", "date": r["planned_date"]})

    for r in rows(con, f"""SELECT s.text,s.params,s.result,e.name ename,e.planned_date,e.id eid
                           FROM steps s
                           JOIN experiments e ON e.id=s.experiment_id
                           JOIN phases ph ON ph.id=e.phase_id
                           JOIN projects p ON p.id=ph.project_id
                           WHERE p.owner_id=?
                             AND (s.text LIKE ? OR s.result LIKE ? OR s.params LIKE ?)""" + oc + """
                           ORDER BY e.planned_date DESC LIMIT 25""",
                  (owner_id, like, like, like)):
        p = load_params(r["params"])
        bits = []
        if p:
            bits.append(param_text(p))
        if r["result"]:
            bits.append("结果 " + r["result"])
        hits.append({"kind": "步骤", "id": r["eid"], "title": r["text"],
                     "sub": " ｜ ".join(bits), "parent": r["ename"], "date": r["planned_date"]})

    for r in rows(con, """SELECT g.id,g.name,g.status FROM goals g
                          JOIN phases ph ON ph.id=g.phase_id
                          JOIN projects p ON p.id=ph.project_id
                          WHERE p.owner_id=? AND g.name LIKE ? LIMIT 10""", (owner_id, like)):
        hits.append({"kind": "目标", "id": r["id"], "title": r["name"], "sub": r["status"]})

    for r in rows(con, """SELECT DISTINCT e.id,e.name,e.status,e.planned_date,t.name tname
                          FROM tags t
                          JOIN experiment_tags et ON et.tag_id=t.id
                          JOIN experiments e ON e.id=et.experiment_id
                          JOIN phases ph ON ph.id=e.phase_id
                          JOIN projects p ON p.id=ph.project_id
                          WHERE p.owner_id=? AND (t.name LIKE ? OR t.aliases LIKE ?) AND """ + tsc + oc + """
                          ORDER BY e.planned_date DESC LIMIT 20""", (owner_id, like, like) + tsa):
        hits.append({"kind": "标签", "id": r["id"], "title": r["name"],
                     "sub": "#" + r["tname"], "date": r["planned_date"]})

    for r in rows(con, f"SELECT id,name,desc FROM templates WHERE ({psc}) AND (name LIKE ? OR desc LIKE ?) LIMIT 10",
                  psa + (like, like)):
        hits.append({"kind": "模板", "id": r["id"], "title": r["name"], "sub": r["desc"]})

    for r in rows(con, f"SELECT id,title,brand FROM manuals WHERE ({msc}) AND (title LIKE ? OR brand LIKE ?"
                       f" OR text LIKE ?) LIMIT 10", msa + (like, like, like)):
        hits.append({"kind": "说明书", "id": r["id"], "title": r["title"], "sub": r["brand"]})

    # 给"实验类"命中挂上标签，前端显示 chips，点一下就能按标签再筛
    ids = [h["id"] for h in hits if h["kind"] in ("实验", "步骤", "标签", "当天")]
    if ids:
        marks = ",".join("?" * len(ids))
        tagmap = {}
        for r in rows(con, f"""SELECT et.experiment_id eid, t.name FROM experiment_tags et
                               JOIN tags t ON t.id=et.tag_id
                               WHERE et.experiment_id IN ({marks}) AND {tsc}""",
                      tuple(ids) + tsa):
            tagmap.setdefault(r["eid"], []).append(r["name"])
        for h in hits:
            if h["kind"] in ("实验", "步骤", "标签", "当天"):
                h["tags"] = tagmap.get(h["id"], [])
    con.close()
    return {"q": q, "hits": hits}

def _tag_hits(con, q, owner_id, oc="", u=None):
    """按标签筛实验：kind 统一是"实验"，副标题标出是哪个标签。"""
    like = "%" + q + "%"
    hits = []
    tsc, tsa = personal_scope_sql(u, "t") if u else ("1=1", ())
    for r in rows(con, """SELECT DISTINCT e.id,e.name,e.status,e.planned_date,t.name tname
                          FROM tags t
                          JOIN experiment_tags et ON et.tag_id=t.id
                          JOIN experiments e ON e.id=et.experiment_id
                          JOIN phases ph ON ph.id=e.phase_id
                          JOIN projects p ON p.id=ph.project_id
                          WHERE p.owner_id=? AND (t.name LIKE ? OR t.aliases LIKE ?) AND """ + tsc + oc + """
                          ORDER BY e.planned_date DESC LIMIT 40""", (owner_id, like, like) + tsa):
        hits.append({"kind": "实验", "id": r["id"], "title": r["name"],
                     "sub": "失败" if r["status"] == "failed" else "",
                     "date": r["planned_date"], "tags": [r["tname"]]})
    return hits

def _date_hint(q):
    m = re.fullmatch(r"\s*(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})\s*", q)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.fullmatch(r"\s*(\d{1,2})[-/.](\d{1,2})\s*", q)
    if m:
        return f"{date.today().year:04d}-{int(m.group(1)):02d}-{int(m.group(2)):02d}"
    m = re.fullmatch(r"\s*(\d{1,2})月(\d{1,2})[日号]?\s*", q)
    if m:
        return f"{date.today().year:04d}-{int(m.group(1)):02d}-{int(m.group(2)):02d}"
    return None

def export_md(u):
    st = build_state(u)
    out = ["# 实验记录导出", "", f"导出时间：{datetime.now():%Y-%m-%d %H:%M}", ""]
    for p in st["projects"]:
        out.append(f"## 项目：{p['name']}（{p['code']}）")
        out.append(f"> 目标进度：{p['goals_done']}/{p['goals_total']}")
        out.append("")
        for ph in p["phases"]:
            out.append(f"### 模块 · {ph['name']}")
            out.append("")
            for g in ph["goals"]:
                mark = "x" if g["status"] == "done" else " "
                extra = f"（达成于 {g['done_date']}）" if g["done_date"] else ""
                out.append(f"- [{mark}] **目标：{g['name']}**{extra}")
                for e in g["experiments"]:
                    out.append(f"  - {e['planned_date']} · {e['name']}（{e['category']}）· {e['status']}")
                    for s in e["steps"]:
                        out.append(f"    {s['seq']}. [{'x' if s['status']=='done' else ' '}] {s['text']}")
                        if s["params"]:
                            out.append(f"       - 参数：{param_text(s['params'])}")
                        if s["result"]:
                            out.append(f"       - 结果：{s['result']}")
                out.append("")
    return "\n".join(out)

# --------------------------------------------------------------------------
# 一句话安排
# --------------------------------------------------------------------------

DATE_WORDS = [("大后天", 3), ("后天", 2), ("明天", 1), ("明日", 1),
              ("今天", 0), ("今日", 0), ("昨天", -1)]
WEEK = {"一": 0, "二": 1, "三": 2, "四": 3, "五": 4, "六": 5, "日": 6, "天": 6}

def parse_date_text(text, default=None):
    today = date.today()
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            pass
    m = re.search(r"(\d{1,2})月(\d{1,2})[日号]", text)
    if m:
        try:
            return date(today.year, int(m.group(1)), int(m.group(2)))
        except ValueError:
            pass
    m = re.search(r"(?<!\d)(\d{1,2})[-/](\d{1,2})(?!\d)", text)
    if m:
        try:
            return date(today.year, int(m.group(1)), int(m.group(2)))
        except ValueError:
            pass
    m = re.search(r"(?:周|星期)([一二三四五六日天])", text)
    if m:
        return today + timedelta(days=(WEEK[m.group(1)] - today.weekday()) % 7)
    for w, off in DATE_WORDS:
        if w in text:
            return today + timedelta(days=off)
    return default or today

DATE_TOKEN = re.compile(
    r"\d{4}-\d{1,2}-\d{1,2}|\d{1,2}月\d{1,2}[日号]?|\d{1,2}[-/]\d{1,2}"
    r"|(?:周|星期)[一二三四五六日天]|大后天|后天|明天|明日|今天|今日|昨天")

def split_items(text):
    s = DATE_TOKEN.sub(" ", text)
    # "5 个 PCR" 的空格会把数量和名称拆散，先把中文/数字/英文之间的空格收掉
    s = re.sub(r"(?<=[\u4e00-\u9fa5])\s+(?=[\u4e00-\u9fa5\d])", "", s)
    s = re.sub(r"(?<=\d)\s+(?=[\u4e00-\u9fa5])", "", s)
    s = re.sub(r"(?<=[\u4e00-\u9fa5])\s+(?=[A-Za-z0-9])", "", s)
    s = re.sub(r"(?<=[A-Za-z0-9])\s+(?=[\u4e00-\u9fa5])", "", s)
    # 英文单词之间的空格要留住（"Taq Mix" 不能拆成两个）
    s = re.sub(r"(?<=[A-Za-z0-9])\s+(?=[A-Za-z0-9])", "\x00", s)
    for w in ["帮我", "安排", "计划", "准备", "要做", "要做的是", "需要做", "做一下", "做",
              "上午", "下午", "晚上", "明早", "今早", "还有", "然后", "另外", "以及"]:
        s = s.replace(w, " ")
    parts = re.split(r"[、,，;；/\s]+|和|跟|与|及", s)
    out = []
    for p in parts:
        p = p.replace("\x00", " ").strip(" 。.·:：")
        if p and p not in out:
            out.append(p)
    return out


_CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
_QTY_RE = re.compile(r"^\s*(\d{1,2}|[一二两三四五六七八九十]{1,2})\s*(个|次|管|批|份|条|组|只|板)?\s*")


def take_qty(item):
    """"5 个 PCR" → ("PCR", 5)；没说数量就是 1。"""
    m = _QTY_RE.match(item or "")
    if not m:
        return (item or "").strip(), 1
    num, unit = m.group(1), m.group(2)
    rest = (item or "")[m.end():].strip(" 。.·:：")
    if not rest:
        return (item or "").strip(), 1
    # 没有量词时，要求数字后面有空格，避免把 "2×Taq" 这类当成数量
    if not unit and not re.match(r"^\s", (item or "")[m.end(1):]):
        return (item or "").strip(), 1
    if num.isdigit():
        n = int(num)
    elif num == "十":
        n = 10
    elif len(num) == 1:
        n = _CN_NUM.get(num, 1)
    else:
        n = 1
    return rest, max(1, min(n, 20))

def match_template(con, name, u=None):
    if u:
        sc, sa = personal_scope_sql(u)
        ts = rows(con, f"SELECT id,name FROM templates WHERE {sc} ORDER BY uses DESC, id", sa)
    else:
        ts = rows(con, "SELECT id,name FROM templates ORDER BY uses DESC, id")
    low = name.lower()
    for t in ts:
        if t["name"].lower() == low:
            return t
    for t in ts:
        if low and (low in t["name"].lower() or t["name"].lower() in low):
            return t
    best, score = None, 0
    for t in ts:
        sc = len(set(name) & set(t["name"]))
        if sc > score:
            best, score = t, sc
    return best if score >= 2 else None

def owned_phase(con, phase_id, owner_id):
    return one(con, """SELECT ph.* FROM phases ph JOIN projects p ON p.id=ph.project_id
                       WHERE ph.id=? AND p.owner_id=?""", (phase_id, owner_id))

def plan_experiments(con, text, phase_id=None, goal_id=None, owner_id=0, viewer=None):
    target = parse_date_text(text)
    items = split_items(text)
    if phase_id:
        if not owned_phase(con, phase_id, owner_id):
            return {"error": "这个模块不属于你"}, 403
    if not phase_id:
        ph = one(con, """SELECT ph.id FROM phases ph JOIN projects p ON p.id=ph.project_id
                         WHERE p.owner_id=? ORDER BY p.id, ph.seq LIMIT 1""", (owner_id,))
        phase_id = ph["id"] if ph else None
    if not phase_id:
        return {"error": "还没有模块，先建一个"}, 400
    if goal_id and not one(con, "SELECT id FROM goals WHERE id=? AND phase_id=?", (goal_id, phase_id)):
        goal_id = 0
    if not goal_id:
        g = one(con, "SELECT id FROM goals WHERE phase_id=? AND status='running' ORDER BY seq LIMIT 1", (phase_id,)) \
            or one(con, "SELECT id FROM goals WHERE phase_id=? ORDER BY seq LIMIT 1", (phase_id,))
        goal_id = g["id"] if g else 0

    created, unmatched, skipped = [], [], []
    proj = project_of_phase(con, phase_id)
    proj_id = proj["id"] if proj else 0
    for item in items:
        item, qty = take_qty(item)
        if len(re.sub(r"[^\u4e00-\u9fa5A-Za-z0-9]", "", item)) < 2:
            continue
        t = match_template(con, item, viewer)
        # 没对上模板就不建：绝不用用户原话里的碎片当实验名
        if not t:
            unmatched.append(item)
            continue
        name = t["name"]
        # 只说一次且当天已存在同名实验 → 跳过；说了数量（qty>1）就照数建
        if qty == 1:
            dup = one(con, """SELECT e.id FROM experiments e JOIN phases ph ON ph.id=e.phase_id
                              WHERE ph.project_id=? AND e.planned_date=? AND e.name=?""",
                      (proj_id, target.isoformat(), name))
            if dup:
                skipped.append(name)
                continue
        tsteps = rows(con, "SELECT * FROM template_steps WHERE template_id=? ORDER BY seq,id", (t["id"],))
        for k in range(qty):
            nm = f"{name} {k + 1}" if qty > 1 else name
            eid = insert(con,
                         "INSERT INTO experiments(phase_id,goal_id,name,status,planned_date,notes,"
                         "template_id,template_name,category) VALUES(?,?,?,?,?,?,?,?,?)",
                         (phase_id, goal_id, nm, "planned", target.isoformat(), "",
                          t["id"], t["name"], t["name"]))
            for i, s in enumerate(tsteps, 1):
                insert(con, "INSERT INTO steps(experiment_id,seq,text,params) VALUES(?,?,?,?)",
                       (eid, i, s["text"], s["params"]))
            created.append({"id": eid, "name": nm, "template": t["name"],
                            "steps": len(tsteps), "said": item})
        run(con, "UPDATE templates SET uses=uses+1, last_used=? WHERE id=?", (target.isoformat(), t["id"]))
    if proj:
        touch_project(con, proj["id"])
    return {"date": target.isoformat(), "created": created, "unmatched": unmatched, "skipped": skipped}, 200

# --------------------------------------------------------------------------
# 上传记录 → 解析步骤
# --------------------------------------------------------------------------

PARAM_KV = re.compile(r"([\u4e00-\u9fa5]{2,6})\s*[=:：]\s*([^,，;；、:：]{1,20})")
PARAM_KEYNUM = re.compile(
    r"(Tm|退火|延伸|温度|时间|浓度|体积|转速|电压|pH|OD)\s*[:：]?\s*"
    r"(\d+(?:\.\d+)?\s*(?:℃|°C|s|sec|min|h|小时|分钟|μL|uL|mL|ng/μL|ng|μg|rpm|V|%))")
STEP_PREFIX = re.compile(r"^\s*(?:\d+[.、)）]|[（(]\d+[)）]|[-*•·–]|\d+\s)\s*")
SKIP_LINE = re.compile(r"^\s*(?:约|大约|预计|总共|合计|耗时|用时)?\s*\d+(?:\.\d+)?\s*(?:h|小时|min|分钟)\s*$")

# OCR 常把 ℃ 读成 C、oC、°C；不归一化的话「58C」不会被认为是带单位的参数
UNIT_C = re.compile(r"(\d(?:\.\d+)?)\s*(?:°|º|o|O)?\s*C(?=\s*[，,。.;；、)）]|\s|$)")

def _fix_units(s):
    return UNIT_C.sub(r"\1℃", s)

def _step_params(body):
    """从一句操作里抽参数键值（Tm、退火、浓度…）。规则版与 AI 回退共用。"""
    body = _fix_units(body)
    kn = {k: v.strip() for k, v in PARAM_KEYNUM.findall(body)}
    kv = {}
    for k, v in PARAM_KV.findall(body):
        k, v = k.strip(), v.strip()
        if k and v:
            kv[k] = v
    for k, v in kn.items():
        kv.setdefault(k, v)
    for k, v in list(kv.items()):
        if k in kn:
            continue
        if any(f"{k2} {v2}" in v for k2, v2 in kn.items()):
            kv.pop(k)
    return kv

def parse_note(text):
    steps = []
    for raw in text.splitlines():
        line = raw.strip()
        if not line or SKIP_LINE.match(line):
            continue
        if re.match(r"^\d{4}[-/年]\d{1,2}", line) and len(line) < 30:
            continue
        if line in ("步骤", "实验步骤", "操作", "流程"):
            continue
        m = STEP_PREFIX.match(line)
        if m:
            steps.append({"text": line[m.end():].strip(), "params": {}})
        elif steps:
            steps[-1]["text"] += " " + line
        else:
            steps.append({"text": line, "params": {}})

    for s in steps:
        s["params"] = _step_params(s["text"])
    return steps

# ---- 文档模式：Word / PDF 抽出来的文本 ----
# 和粘贴的文本不一样：一个段落就是一步，序号经常没有（Word 自动编号不进文本），
# 还混着章节标题、页眉页脚和表格。下面按版面线索分开处理。

DOC_SECTION = re.compile(
    r"^\s*(?:[一二三四五六七八九十百]+\s*[、.．]"
    r"|第\s*[一二三四五六七八九十]+\s*[章节部分]"
    r"|[（(]\s*[一二三四五六七八九十]+\s*[)）])")
DOC_META = re.compile(
    r"^\s*(?:记录人|实验人|操作人|复核人|审核人|日期|时间|编号|版本|姓名|实验日期"
    r"|报告人|指导老师|单位|实验室)\s*[:：]")
DOC_NOISE = re.compile(
    r"^\s*(?:(?:file|https?)://|www\.)"
    r"|^\s*第?\s*\d{1,3}\s*(?:页)?\s*(?:/\s*\d+)?\s*$"
    r"|^\s*\d{1,2}\s*/\s*\d{1,2}\s*$"
    r"|^\s*\d{4}\s*[-/年.]\s*\d{1,2}\s*[-/月.]\s*\d{1,2}\s*日?"
    r"(?:\s*(?:上午|下午)?\s*\d{1,2}\s*:\s*\d{2})?\s*$", re.I)
DOC_SCOPE = re.compile(r"^\s*(?:本规程|本文|本方法|本实验|本标准|该规程|本方案|本流程)")
DOC_SKIP_SECTION = re.compile(r"材料|试剂|仪器|耗材|设备|器材")
DOC_TABLE_HEAD = re.compile(r"^(?:参数|项目|名称|试剂|设置|数值|条件|步骤|说明|备注|用量|体积)$")
DOC_SUBNUM = re.compile(r"^\s*\d+\s*[.．]\s*\d+(?:\s*[.．]\s*\d+)*\s+")

def _is_section(line):
    return bool(DOC_SECTION.match(line))

def _section_title(line):
    return DOC_SECTION.sub("", line).strip(" 、.．:：")

def _split_cells(line):
    """表格行 → 单元格。抽出来的表格用制表符或 ' | ' 分隔。"""
    if "\t" in line:
        cells = [c.strip() for c in line.split("\t")]
    elif " | " in line:
        cells = [c.strip() for c in line.split(" | ")]
    else:
        return []
    cells = [c for c in cells if c]
    return cells if len(cells) >= 2 else []

def parse_doc_note(text, headings=None, merge=True):
    """文档 → 步骤。

    merge=True（PDF）时把折行的续行并回上一步；docx 一段就是一步，不并。
    headings 是 Word 里带标题样式的行，用来认出「材料与试剂」这种整节要跳过的部分。
    """
    heads = {h.strip() for h in (headings or []) if h and h.strip()}
    steps = []
    skip_section = False

    for raw in (text or "").splitlines():
        line = raw.replace("\u3000", " ").strip()
        if not line:
            continue
        if DOC_NOISE.search(line) or DOC_META.match(line) or DOC_SCOPE.match(line):
            continue

        section = line in heads or _is_section(line)
        if section:
            title = _section_title(line) if _is_section(line) else line
            # 「一、材料与试剂」之后的清单不是操作步骤，整节跳过
            skip_section = bool(DOC_SKIP_SECTION.search(title)) and not re.search(
                r"步骤|操作|流程|方法|过程|procedure", title, re.I)
            continue
        if skip_section:
            continue
        if DOC_SUBNUM.match(line) and len(line) < 30:
            continue                    # "2.1 试剂配制" 这种小标题

        cells = _split_cells(line)
        if cells:
            if all(DOC_TABLE_HEAD.match(c) for c in cells):
                continue                # 表头
            k, v = cells[0], cells[1]
            if steps:
                # 表里常把同一步的参数再列一遍，值重复就不再记一次
                if v not in steps[-1]["params"].values():
                    steps[-1]["params"].setdefault(k, v)
            else:
                steps.append({"text": f"{k}：{v}", "params": {k: v}})
            continue

        m = STEP_PREFIX.match(line)
        if m and len(line) - m.end() >= 2:
            steps.append({"text": line[m.end():].strip(), "params": {}})
            continue

        prev = steps[-1]["text"] if steps else ""
        # 短行又没标点 = 多半是标题，别把下一段并进标题里
        if merge and steps and len(prev) > 30 and not re.search(
                r"[。！？；：!?;:）)]\s*$", prev):
            steps[-1]["text"] += line
        else:
            steps.append({"text": line, "params": {}})

    out = []
    for s in steps:
        body = _fix_units(s["text"].strip())     # OCR 常把 ℃ 读成 C，存模板前先纠回来
        if not body or len(body) < 2:
            continue
        params = _step_params(body)
        for k, v in s.get("params", {}).items():
            params.setdefault(k, v)
        out.append({"text": body[:400], "params": _dedupe_params(params)})
    return out[:60]

def _dedupe_params(params):
    """同一句话里的参数表和正文会重复（Tm=58℃ 与 退火温度=58℃），值相同只留先出现的。"""
    seen, out = set(), {}
    for k, v in params.items():
        if v in seen:
            continue
        seen.add(v)
        out[k] = v
    return out

DOC_MAX_BYTES = 15 * 1024 * 1024          # 单份文档上限：15 MB，够一份带图的操作规程
DOC_MAX_B64 = DOC_MAX_BYTES // 3 * 4 + 4096

def _read_doc(name, data):
    """文件字节 → 文本。docparse 不在或读不了，都给出人话错误。"""
    if docparse is None:
        raise ValueError("docparse.py 不在，文档解析没启用。")
    try:
        return docparse.extract(name, data)
    except docparse.DocError as e:
        raise ValueError(str(e))

# --------------------------------------------------------------------------
# AI 层：三档模式（off / api / local），失败自动退回规则
# --------------------------------------------------------------------------

CONFIG_PATH = os.path.join(DATA_DIR, "config.json")

DEFAULT_CFG = {
    "mode": "off",                                    # off | api | local
    "api_base": "https://api.deepseek.com/v1",
    "api_key": "",
    "model": "",
    "ollama_base": "http://127.0.0.1:11434",
    "ollama_model": "",
    "timeout": 25,
    "ocr_engine": "auto",     # auto | local | vision | off
    # 邮箱验证码（自助注册）：QQ/163 用「授权码」当密码，不是登录密码
    "smtp_host": "",          # 例如 smtp.qq.com
    "smtp_port": 465,         # 465 = SSL；587 = STARTTLS
    "smtp_user": "",          # 发件邮箱账号
    "smtp_pass": "",          # QQ/163 的授权码
    "smtp_from": "",          # 发件地址，留空则用 smtp_user
}

class AIError(Exception):
    pass

def load_cfg():
    cfg = dict(DEFAULT_CFG)
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                cfg.update(data)
        except Exception:
            pass
    cfg["api_key"] = decrypt_secret(cfg.get("api_key", ""))
    cfg["smtp_pass"] = decrypt_secret(cfg.get("smtp_pass", ""))
    env = os.environ.get("DEEPSEEK_API_KEY") or os.environ.get("LABNOTE_API_KEY")
    if env and not cfg.get("api_key"):
        cfg["api_key"] = env
    return cfg

def save_cfg(cfg):
    os.makedirs(DATA_DIR, exist_ok=True)
    out = dict(cfg)
    out["api_key"] = encrypt_secret(out.get("api_key", ""))
    out["smtp_pass"] = encrypt_secret(out.get("smtp_pass", ""))
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    secure_file(CONFIG_PATH)

AI_KEYS = ("mode", "api_base", "api_key", "model", "ollama_base", "ollama_model")


def load_user_ai(con, uid):
    """这个用户自己的 AI 设置。没有就是 None（继承服务器默认）。"""
    if not uid:
        return None
    try:
        row = one(con, "SELECT * FROM user_ai WHERE user_id=?", (uid,))
    except Exception:
        return None
    if not row:
        return None
    out = dict(row)
    out["api_key"] = decrypt_secret(out.get("api_key", ""))
    return out


def cfg_for(uid, con=None):
    """服务器 config.json 兜底 + 用户自己的 AI 设置覆盖。

    用户只要保存过自己的 AI 设置，就用他的那一份（空值也算，不再借用服务器 Key）。
    """
    cfg = load_cfg()
    if not uid:
        return cfg
    close = False
    if con is None:
        con = db()
        close = True
    try:
        mine = load_user_ai(con, uid)
    finally:
        if close:
            try:
                con.close()
            except Exception:
                pass
    if mine:
        for k in AI_KEYS:
            cfg[k] = mine.get(k) or ""
        if mine.get("mode") in ("off", "api", "local"):
            cfg["mode"] = mine["mode"]
        else:
            cfg["mode"] = "off"
    return cfg


def mask_key(k):
    k = k or ""
    if len(k) < 10:
        return "***" if k else ""
    return k[:4] + "***" + k[-4:]

def save_user_ai(con, uid, fields):
    """把用户自己的 AI 设置写进去（只覆盖传了的字段）。"""
    row = one(con, "SELECT * FROM user_ai WHERE user_id=?", (uid,))
    cur = dict(row) if row else {"mode": "", "api_base": "", "api_key": "", "model": "",
                                 "ollama_base": "", "ollama_model": "", "ai_consent_at": ""}
    for k in AI_KEYS + ("ai_consent_at",):
        if k in fields:
            cur[k] = str(fields[k] or "").strip()
    if "api_key" in fields:
        cur["api_key"] = encrypt_secret(cur["api_key"])
    if row:
        run(con, "UPDATE user_ai SET mode=?,api_base=?,api_key=?,model=?,ollama_base=?,"
                 "ollama_model=?,ai_consent_at=?,updated=? WHERE user_id=?",
            (cur["mode"], cur["api_base"], cur["api_key"], cur["model"],
             cur["ollama_base"], cur["ollama_model"], cur.get("ai_consent_at", ""), now_str(), uid))
    else:
        run(con, "INSERT INTO user_ai(user_id,mode,api_base,api_key,model,ollama_base,"
                 "ollama_model,ai_consent_at,updated) VALUES(?,?,?,?,?,?,?,?,?)",
            (uid, cur["mode"], cur["api_base"], cur["api_key"], cur["model"],
             cur["ollama_base"], cur["ollama_model"], cur.get("ai_consent_at", ""), now_str()))
    return cur


def cfg_public(uid=0, con=None):
    c = cfg_for(uid, con)
    mine = load_user_ai(con or db(), uid) if uid else None
    return {
        "mode": c.get("mode", "off"),
        "api_base": c.get("api_base", ""),
        "api_key": mask_key(c.get("api_key", "")),
        "has_key": bool(c.get("api_key")),
        "model": c.get("model", ""),
        "ollama_base": c.get("ollama_base", ""),
        "ollama_model": c.get("ollama_model", ""),
        "ocr_engine": c.get("ocr_engine", "auto"),
        "ocr_local": bool(docparse and docparse.ocr_available()),
        "smtp_host": c.get("smtp_host", ""),
        "smtp_port": c.get("smtp_port", 465),
        "smtp_user": c.get("smtp_user", ""),
        "smtp_from": c.get("smtp_from", "") or c.get("smtp_user", ""),
        "has_smtp": bool(c.get("smtp_host") and c.get("smtp_user") and c.get("smtp_pass")),
        "personal": bool(mine),
        "ai_consent": bool(mine and mine.get("ai_consent_at")),
        "ai_consent_at": (mine or {}).get("ai_consent_at", ""),
    }

def ai_consent_ok(con, u):
    """AI 开启时必须先确认过使用告知；AI 关闭时不需要。"""
    if cfg_for(u["id"], con).get("mode", "off") == "off":
        return True
    mine = load_user_ai(con, u["id"])
    return bool(mine and mine.get("ai_consent_at"))

class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        raise urllib.error.HTTPError(req.full_url, code,
                                     "不允许重定向到其他地址", headers, fp)

_NO_REDIRECT_OPENER = urllib.request.build_opener(_NoRedirect)

def safe_ai_base(raw, allow_loopback=False):
    """只允许公网 http(s) 地址；Ollama 额外允许本机回环，拒绝内网/元数据地址。"""
    u = urllib.parse.urlsplit(str(raw or "").strip())
    if u.scheme not in ("http", "https") or not u.hostname:
        return ""
    if u.username or u.password:
        return ""
    try:
        infos = socket.getaddrinfo(u.hostname, None)
    except Exception:
        return ""
    for info in infos:
        try:
            ip = ipaddress.ip_address(info[4][0])
        except ValueError:
            return ""
        if ip.is_loopback:
            if allow_loopback:
                continue
            return ""
        if (ip.is_private or ip.is_link_local or ip.is_reserved or
                ip.is_multicast or ip.is_unspecified):
            return ""
    return str(raw).strip()

def _ai_open(req, timeout):
    return _NO_REDIRECT_OPENER.open(req, timeout=timeout)


def _ai_post(url, body, headers, timeout):
    """发一次请求。把服务端的原话带回来，否则用户只看到一句 HTTP 400。"""
    req = urllib.request.Request(url, data=json.dumps(body, ensure_ascii=False).encode("utf-8"),
                                 headers=headers, method="POST")
    try:
        with _ai_open(req, timeout) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        detail = ""
        try:
            detail = e.read().decode("utf-8", "replace")
        except Exception:
            pass
        msg = detail
        try:
            parsed = json.loads(detail)
            msg = ((parsed.get("error") or {}).get("message") if isinstance(parsed, dict) else "") or detail
        except Exception:
            pass
        raise AIError("服务端 %s：%s" % (e.code, str(msg)[:160]))
    except Exception as e:
        raise AIError("调用失败：" + str(e)[:120])

def list_models(base, key):
    """问服务商要模型列表：GET {base}/models（OpenAI 兼容的通行做法）。

    Ollama 的 /v1/models 也走这个格式；有的网关放在 /models 而不是 /v1/models，
    所以先试 base/models，再试把 /v1 去掉的根路径。
    """
    tries = [base + "/models"]
    if base.endswith("/v1"):
        tries.append(base[:-3] + "/models")
    last = ""
    for url in tries:
        req = urllib.request.Request(url, headers={
            "Authorization": "Bearer " + key, "Content-Type": "application/json"})
        try:
            with _ai_open(req, 15) as r:
                data = json.loads(r.read().decode("utf-8", "replace"))
        except urllib.error.HTTPError as e:
            detail = ""
            try:
                detail = e.read().decode("utf-8", "replace")
            except Exception:
                pass
            if e.code in (401, 403):
                raise AIError("Key 不对，或者没有权限（HTTP %s）" % e.code)
            last = "HTTP %s %s" % (e.code, detail[:100])
            continue
        except Exception as e:
            last = str(e)[:100]
            continue

        items = None
        if isinstance(data, dict):
            items = data.get("data") or data.get("models") or []
        elif isinstance(data, list):
            items = data
        ids = []
        for it in items or []:
            if isinstance(it, str):
                mid = it
            elif isinstance(it, dict):
                mid = it.get("id") or it.get("model") or it.get("name")
            else:
                mid = None
            if mid and isinstance(mid, str):
                ids.append(mid)
        ids = sorted(set(ids))
        if ids:
            return ids[:500]
    raise AIError(last or "拿不到模型列表")

def ai_json(system, user, timeout=None, image=None, mime="image/jpeg", images=None, cfg=None):
    """调模型，只要 JSON。失败抛 AIError，调用方退回规则。

    image / images 非空时走多模态：在线 API 用多个 image_url + data URI，Ollama 用 images 数组。
    """
    cfg = cfg or load_cfg()
    mode = cfg.get("mode", "off")
    if mode == "off":
        raise AIError("AI 已关闭")
    imgs = [x for x in (images or []) if x]
    if not imgs and image:
        imgs = [image]
    if mode == "api":
        key = cfg.get("api_key") or ""
        if not key:
            raise AIError("没填 API Key")
        if not safe_ai_base(cfg.get("api_base") or ""):
            raise AIError("API 地址不安全或不可达，请在设置里填写公网 http(s) 地址")
        url = (cfg.get("api_base") or "").rstrip("/") + "/chat/completions"
        if imgs:
            content = [{"type": "text", "text": user}]
            for x in imgs:
                content.append({"type": "image_url",
                                "image_url": {"url": f"data:{mime};base64,{x}"}})
        else:
            content = user
        body = {
            "model": cfg.get("model") or "deepseek-chat",
            "temperature": 0,
            "response_format": {"type": "json_object"},
            "messages": [{"role": "system", "content": system},
                         {"role": "user", "content": content}],
        }
        headers = {"Content-Type": "application/json", "Authorization": "Bearer " + key}
    else:
        if not safe_ai_base(cfg.get("ollama_base") or "http://127.0.0.1:11434", allow_loopback=True):
            raise AIError("Ollama 地址只能是本机回环地址（127.0.0.1/localhost）")
        url = (cfg.get("ollama_base") or "http://127.0.0.1:11434").rstrip("/") + "/api/chat"
        msg = {"role": "user", "content": user}
        if imgs:
            msg["images"] = imgs
        body = {
            "model": cfg.get("ollama_model") or "qwen2.5:7b",
            "stream": False,
            "format": "json",
            "options": {"temperature": 0},
            "messages": [{"role": "system", "content": system}, msg],
        }
        headers = {"Content-Type": "application/json"}

    to = timeout or cfg.get("timeout", 25)
    try:
        data = _ai_post(url, body, headers, to)
    except AIError as first:
        # 不是所有 OpenAI 兼容服务都支持 response_format（DeepSeek 就挑提示词里有没有 "json"）。
        # 去掉它再试一次，成了就用；还失败就把最初的错误抛出去。
        if mode == "api" and "response_format" in body:
            retry = dict(body)
            retry.pop("response_format", None)
            try:
                data = _ai_post(url, retry, headers, to)
            except AIError:
                raise first
        else:
            raise

    if mode == "api":
        content = ((data.get("choices") or [{}])[0].get("message") or {}).get("content", "")
    else:
        content = (data.get("message") or {}).get("content", "")
    content = (content or "").strip()
    if content.startswith("```"):
        content = re.sub(r"^```[a-zA-Z]*\s*|\s*```$", "", content).strip()
    try:
        return json.loads(content)
    except Exception:
        raise AIError("模型没返回合法 JSON")

AI_PARSE_SYSTEM = (
    "你是实验记录结构化助手。把用户粘贴的一次实验记录，抽取成有序步骤，只输出 JSON。\n"
    "规则：\n"
    "1. 只抽取原文里出现的内容，绝不补充原文没有的步骤。\n"
    "2. 每个步骤 text 去掉序号，保留操作描述。\n"
    "3. params 只放可量化参数（温度/时间/浓度/体积/转速/pH/退火/延伸等），键 2-6 字，值带单位。\n"
    "4. 输出格式：{\"steps\":[{\"text\":\"...\",\"params\":{\"Tm\":\"58℃\"}}]}"
)

def _steps_of(out):
    """模型给的 JSON → 干净的步骤列表（不抛错）。"""
    steps = out.get("steps") or []
    clean = []
    for s in steps[:40]:
        if not isinstance(s, dict):
            continue
        t = str(s.get("text", "")).strip()
        if not t:
            continue
        p = s.get("params") or {}
        if not isinstance(p, dict):
            p = {}
        p = {str(k)[:8]: str(v)[:24] for k, v in p.items() if str(v).strip()}
        clean.append({"text": t[:200], "params": p})
    return clean

def _clean_ai_steps(out):
    """模型给的 JSON → 步骤；一条都没有就报错，让调用方退回规则。"""
    clean = _steps_of(out)
    if not clean:
        raise AIError("没抽到步骤")
    return clean

def _clean_measured(out):
    """这次测出来的数值。不转步骤，只用来在确认页提示一句。"""
    raw = out.get("measured") or []
    res = []
    for it in raw[:20]:
        if isinstance(it, dict):
            n = str(it.get("name") or "").strip()
            v = str(it.get("value") or "").strip()
            if n or v:
                res.append({"name": n[:12], "value": v[:24]})
        elif isinstance(it, str) and it.strip():
            res.append({"name": "", "value": it.strip()[:24]})
    return res

def ai_parse_note(text, cfg=None):
    return _clean_ai_steps(ai_json(AI_PARSE_SYSTEM, text, cfg=cfg))

# 提示词：改这里就改了「拍照 → 步骤」的全部行为。改完重启服务生效。
# 设计要点：
#   * steps 只放"下一次还要照着做的动作"，params 放"事先定好的条件"，
#     measured 放"这次测出来的数值"——三者不写清楚，模型会把测得的浓度当成一步操作；
#   * 标题最容易错：有人不写标题、有人写「2 转化」这种带编号的，所以单独一节讲；
#   * 有些人的笔记是箭头流程图（A → B → C），箭头本身就是"下一步"，要按箭头拆步。
AI_VISION_SYSTEM = (
    "你是实验记录识别助手。用户给你一张照片：手写的实验记录、打印的操作规程、"
    "箭头/流程图式的步骤，或者一张原始记录表。把照片里的内容分成三类，只输出 JSON：\n"
    "  title    这次实验的标题\n"
    "  steps    下一次还要照着做的骨架步骤（按发生顺序）\n"
    "  measured 这一次实际测出来的数值\n"
    "\n"
    "【一、title 怎么定】\n"
    "1. title 是「这次做的是什么实验」，不是一个步骤，也不是试剂清单，更不是日期。\n"
    "2. 标题前面的编号一律去掉，只留后面那个短句：\n"
    "   「2 转化」→「转化」；「1. 质粒提取」→「质粒提取」；「实验三：酶切验证」→「酶切验证」；\n"
    "   「① PCR」→「PCR」；「Part 2 连接」→「连接」；「No.3 涂板」→「涂板」。\n"
    "3. 标题和步骤写在同一行时（如「PCR 扩增 1）95℃ 3 min…」），只取实验名「PCR 扩增」。\n"
    "4. 整页只做一件事，就取最上面那行像名称的短句；上面被划掉、涂改的不要。\n"
    "5. 实在没有像标题的，输出空字符串 \"\"，绝对不要拿第一步或某个参数凑标题。\n"
    "\n"
    "【二、steps 怎么抽】\n"
    "1. 只放开一次实验时还要执行的动作（取、加、混匀、离心、上机、跑胶、涂板…），"
    "按发生顺序，一步一句，去掉序号。\n"
    "2. 箭头就是「下一步」：遇到 A → B → C、方框之间画箭头、↓、⇒、⟶ 这类写法，"
    "把箭头串起来的每个动作拆成独立步骤，并按箭头方向排序。\n"
    "   例：「取菌液 → 冰浴 30 min → 42℃ 90 s → 涂板」要拆成 4 步，不是 1 步。\n"
    "   分叉时按从左到右、从上到下的顺序展开，不要合并、不要漏掉分支。\n"
    "3. 缩写照原文保留，不要按常识补全：写了「42℃ 90 s」就只写这个，别补「热激」。\n"
    "4. 只抽照片里真的出现的内容，不补充、不推论。手写认不准的地方宁可整句丢掉，也不要猜。\n"
    "\n"
    "【三、数字归哪边】\n"
    "1. 事先定的条件（56℃ 水浴 30 min、12000 rpm 10 min、Tm 58℃、25 μL 体系、35 个循环）"
    "→ 放进该步骤的 params。\n"
    "2. 这次测到的结果（回收 42 ng/μL、产量 3.2 μg、浓度 120 ng/μL、OD 0.83、条带 500 bp、"
    "得率 12%）→ 放进 measured，绝对不能写进 steps，也不能塞进 params。\n"
    "3. 材料清单、试剂清单、仪器清单、注意事项、日期、记录人、页码——三类都不要。\n"
    "\n"
    "【四、格式】\n"
    "params 的键 2-6 个字、值带单位；measured 的 name 写测的是什么，value 写数值加单位。\n"
    "输出：{\"title\":\"转化\",\"steps\":[{\"text\":\"...\",\"params\":{\"温度\":\"42℃\"}}],"
    "\"measured\":[{\"name\":\"回收浓度\",\"value\":\"42 ng/μL\"}]}\n"
    "什么都认不出：{\"title\":\"\",\"steps\":[],\"measured\":[]}"
)

VISION_USER = (
    "识别这张实验记录照片，按 JSON 输出。\n"
    "三个最容易错的地方：\n"
    "1）标题只放 title，并且去掉标题前的编号（「2 转化」→「转化」）；\n"
    "2）有箭头就把箭头展开成一步一步的 steps，别合成一句；\n"
    "3）这次测出来的数值放 measured，不要变成步骤。"
)

# 模型有时不肯去掉编号，这里再兜一层：剥掉「2 」「实验三：」「①」「(1)」「Part 2」这类前缀
TITLE_LABEL = re.compile(
    r"^\s*(?:"
    r"第\s*[0-9一二三四五六七八九十]+\s*[个次份组]?\s*[、.．:：]?\s*"
    r"|[0-9]{1,2}\s*[、.．)）:：]\s*"
    r"|[0-9]{1,2}\s+(?=\S)"                      # 「2 转化」这种：数字后面直接空格
    r"|[（(]\s*[0-9一二三四五六七八九十]{1,2}\s*[)）]\s*"
    r"|[①②③④⑤⑥⑦⑧⑨⑩]\s*"
    r"|[一二三四五六七八九十]{1,3}\s*[、.．:：]\s*"   # 「三、提质粒」
    r"|实验\s*[0-9一二三四五六七八九十]+\s*[、.．:：\-—]?\s*"
    r"|part\s*[0-9]+\s*[.:：\-—]?\s*"
    r"|no\.?\s*[0-9]+\s*[.:：\-—]?\s*"
    r")", re.I)

def _clean_vision_title(t):
    """标题兜底清洗：去编号、去书名号引号、去尾部标点。"""
    t = str(t or "").strip().strip("《》〈〉\"'“”‘’「」『』[]【】 ")
    for _ in range(3):
        nxt = TITLE_LABEL.sub("", t).strip(" 、.．:：-—·•　")
        if nxt == t:
            break
        t = nxt
    return t[:40]

def ai_parse_image(image_b64, mime="image/jpeg", cfg=None):
    """照片 → (步骤, 标题, 测得的数据)。走多模态，不经过 OCR 文本这一层。"""
    # 想自己调提示词：在 data/config.json 里加 "vision_prompt": "……" 即可覆盖内置的
    cfg = cfg or load_cfg()
    system = str(cfg.get("vision_prompt") or AI_VISION_SYSTEM)
    out = ai_json(system, VISION_USER, timeout=60, image=image_b64, mime=mime, cfg=cfg)
    steps = _steps_of(out)
    measured = _clean_measured(out)
    title = _clean_vision_title(out.get("title"))
    if not steps:
        if measured:
            raise AIError("只认出了 %d 项测量数据，没抽出可用的操作步骤" % len(measured))
        raise AIError("没抽到步骤")
    return steps, title, measured

AI_PLAN_SYSTEM = (
    "你是实验室排期助手。把用户的一句话翻译成一段 JSON，只输出 JSON。\n"
    "规则：\n"
    "1. date 用 YYYY-MM-DD。相对说法（今天/明天/后天/周X/12月5日）以给定的 today 为基准换算。\n"
    "2. items 是用户要做的实验，拆成一个个独立实验，每项 raw 填用户原话里的叫法。\n"
    "3. 用户说了数量就填 count（「5 个 PCR」→count=5，「两管转化」→count=2），没说填 1；"
    "同一个实验只出一条，不要因为有数量就拆成多条。\n"
    "4. template_id 只能从给出的 templates 里选；没有合适的填 null，不要编造。\n"
    "5. goal_id 只能从给出的 goals 里选最相关的一个；不确定填 null。\n"
    "6. 输出格式：{\"date\":\"2026-12-03\",\"items\":[{\"raw\":\"PCR\",\"count\":5,\"template_id\":1,\"goal_id\":1}]}"
)

AI_FIX_SYSTEM = (
    "用户说的话可能来自语音输入法，会有同音错字。请把它整理成一句能直接安排实验的话。\n"
    "规则：\n"
    "1. 只纠错别字和同音字、补全省略的词，不要改变用户意图，不要改数量，不要添加没提到的实验。\n"
    "2. 实验名尽量对上给出的技能名，例如「成文似学」→「成蚊饲血」、「飞行能力」→「飞行能力测试」。\n"
    "3. 保持原句结构（日期 + 做 + 数量 + 实验）。\n"
    "4. 如果原句没有问题，原样返回。\n"
    "只输出 JSON：{\"text\":\"整理后的句子\",\"fixed\":true 或 false}"
)


def ai_fix_plan_text(text, tpl_names, cfg=None):
    """语音识别出来的话先让模型纠一遍同音字，再拿去排期。"""
    user = json.dumps({"saying": text, "templates": tpl_names}, ensure_ascii=False)
    j = ai_json(AI_FIX_SYSTEM, user, timeout=25, cfg=cfg)
    fixed = str(j.get("text") or "").strip()
    return (fixed or text)[:200]


def ai_plan(con, text, u):
    owner_id = u["id"]
    acfg = cfg_for(owner_id, con)
    sc, sa = personal_scope_sql(u)
    tpls = rows(con, f"SELECT id,name FROM templates WHERE {sc} ORDER BY id", sa)
    goals = rows(con, """SELECT g.id,g.name,ph.name AS module FROM goals g
                         JOIN phases ph ON ph.id=g.phase_id
                         JOIN projects p ON p.id=ph.project_id
                         WHERE p.owner_id=? ORDER BY g.id""", (owner_id,))
    today = date.today()
    user = json.dumps({
        "today": today.isoformat(),
        "weekday": "周" + "一二三四五六日"[today.weekday()],
        "templates": tpls,
        "goals": goals,
        "saying": text,
    }, ensure_ascii=False)
    out = ai_json(AI_PLAN_SYSTEM, user, cfg=acfg)

    ds = str(out.get("date") or "").strip()
    try:
        target = date.fromisoformat(ds)
    except Exception:
        target = today

    tpl_ids = {t["id"]: t for t in tpls}
    goal_ids = {g["id"]: g for g in goals}
    items = []
    for it in (out.get("items") or [])[:10]:
        if not isinstance(it, dict):
            continue
        raw = str(it.get("raw") or "").strip()
        if not raw:
            continue
        raw, qty2 = take_qty(raw)
        tid = it.get("template_id")
        tid = int(tid) if isinstance(tid, (int, float)) or (isinstance(tid, str) and tid.isdigit()) else 0
        if tid not in tpl_ids:
            tid = 0
        gid = it.get("goal_id")
        gid = int(gid) if isinstance(gid, (int, float)) or (isinstance(gid, str) and gid.isdigit()) else 0
        if gid not in goal_ids:
            gid = 0
        cnt = it.get("count")
        try:
            cnt = int(cnt)
        except (TypeError, ValueError):
            cnt = 1
        cnt = max(1, min(cnt, 20)) if cnt else 1
        if qty2 > 1:                      # 模型漏了 count，从原话里兜一下
            cnt = qty2
        items.append({"raw": raw[:60], "template_id": tid, "goal_id": gid, "count": cnt})
    if not items:
        raise AIError("没听懂要做什么")

    first_phase = one(con, """SELECT ph.id FROM phases ph JOIN projects p ON p.id=ph.project_id
                              WHERE p.owner_id=? ORDER BY p.id, ph.seq LIMIT 1""", (owner_id,))
    default_phase = first_phase["id"] if first_phase else 0
    default_goal = 0
    if default_phase:
        g = one(con, "SELECT id FROM goals WHERE phase_id=? AND status='running' ORDER BY seq LIMIT 1", (default_phase,)) \
            or one(con, "SELECT id FROM goals WHERE phase_id=? ORDER BY seq LIMIT 1", (default_phase,))
        default_goal = g["id"] if g else 0

    created, unmatched, skipped = [], [], []
    for it in items:
        gid = it["goal_id"]
        g = one(con, "SELECT phase_id FROM goals WHERE id=?", (gid,)) if gid else None
        phase_id = g["phase_id"] if g else default_phase
        if not phase_id:
            continue
        tpl_id = it["template_id"]
        tpl = one(con, f"SELECT * FROM templates WHERE id=? AND {sc}", (tpl_id,) + sa) if tpl_id else None
        # 没对上模板就不建：不用用户原话当实验名
        if not tpl:
            unmatched.append(it["raw"])
            continue
        name = tpl["name"]
        proj = project_of_phase(con, phase_id)
        cnt = it.get("count") or 1
        if cnt == 1:
            dup = one(con, """SELECT e.id FROM experiments e JOIN phases ph ON ph.id=e.phase_id
                              WHERE ph.project_id=? AND e.planned_date=? AND e.name=?""",
                      (proj["id"] if proj else 0, target.isoformat(), name))
            if dup:
                skipped.append(name)
                continue
        tsteps = rows(con, "SELECT * FROM template_steps WHERE template_id=? ORDER BY seq,id", (tpl_id,))
        for k in range(cnt):
            nm = f"{name} {k + 1}" if cnt > 1 else name
            eid = insert(con,
                         "INSERT INTO experiments(phase_id,goal_id,name,status,planned_date,notes,"
                         "template_id,template_name,category) VALUES(?,?,?,?,?,?,?,?,?)",
                         (phase_id, gid or default_goal, nm, "planned", target.isoformat(), "",
                          tpl_id, tpl["name"], tpl["name"]))
            for i, s in enumerate(tsteps, 1):
                insert(con, "INSERT INTO steps(experiment_id,seq,text,params) VALUES(?,?,?,?)",
                       (eid, i, s["text"], s["params"]))
            created.append({"id": eid, "name": nm, "template": tpl["name"],
                            "steps": len(tsteps), "said": it["raw"]})
        run(con, "UPDATE templates SET uses=uses+1, last_used=? WHERE id=?", (target.isoformat(), tpl_id))
    proj = project_of_phase(con, default_phase) if default_phase else None
    if proj:
        touch_project(con, proj["id"])
    return {"date": target.isoformat(), "created": created,
            "unmatched": unmatched, "skipped": skipped}, 200

def ai_ping(cfg=None):
    out = ai_json("你是一个连通性测试。只输出 JSON {\"ok\":true}", "ping", cfg=cfg)
    return bool(out.get("ok", True))

# --------------------------------------------------------------------------
# HTTP
# --------------------------------------------------------------------------

def lan_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        try:
            return socket.gethostbyname(socket.gethostname())
        except Exception:
            return "127.0.0.1"

class Handler(BaseHTTPRequestHandler):
    server_version = "LabNote/0.6"
    # 卡住不发的请求不能无限占住一个线程。
    timeout = 30

    def log_message(self, fmt, *args):
        pass

    # ---- 响应 ----
    def _send(self, code, body, ctype="application/json; charset=utf-8", cache="no-store"):
        data = body if isinstance(body, bytes) else str(body).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", cache)
        # 基础安全头：外网（隧道 / 公网）访问时也够用
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "same-origin")
        self.send_header("X-Frame-Options", "SAMEORIGIN")
        self.send_header("Content-Security-Policy",
                         "default-src 'self'; img-src 'self' data: blob:; "
                         "script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; "
                         "connect-src 'self'; object-src 'none'; base-uri 'self'; "
                         "form-action 'self'; frame-ancestors 'self'")
        for k, v in getattr(self, "_extra_headers", []):
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False), "application/json; charset=utf-8")

    def _err(self, msg, code=400):
        self._json({"error": msg}, code)

    def _body(self, max_bytes=MAX_BODY_BYTES):
        try:
            n = int(self.headers.get("Content-Length") or 0)
        except (TypeError, ValueError):
            raise BodyTooLarge()
        if n < 0:
            raise BodyTooLarge()
        if n > max_bytes:
            raise BodyTooLarge()
        if not n:
            return {}
        try:
            raw = self.rfile.read(n)
            if len(raw) > max_bytes:
                raise BodyTooLarge()
            return json.loads(raw.decode("utf-8"))
        except BodyTooLarge:
            raise
        except Exception:
            return {}

    # ---- 会话 ----
    def _cookie_token(self):
        raw = self.headers.get("Cookie") or ""
        try:
            jar = SimpleCookie()
            jar.load(raw)
            morsel = jar.get(COOKIE_NAME)
            return morsel.value if morsel else ""
        except Exception:
            return ""

    def _user(self):
        if not hasattr(self, "_cached_user"):
            self._cached_user = session_user(self._cookie_token())
        return self._cached_user

    def _behind_https(self):
        """隧道/反向代理转发过来时（serveo、cloudflared、nginx 都会带这个头），cookie 要加 Secure。"""
        proto = (self.headers.get("X-Forwarded-Proto") or "").split(",")[0].strip().lower()
        return proto == "https"

    def _set_session(self, token):
        secure = "; Secure" if self._behind_https() else ""
        self._extra_headers = [("Set-Cookie",
                                f"{COOKIE_NAME}={token}; Path=/; HttpOnly; SameSite=Lax; "
                                f"Max-Age={SESSION_DAYS * 86400}{secure}")]

    def _clear_session(self):
        secure = "; Secure" if self._behind_https() else ""
        self._extra_headers = [("Set-Cookie",
                                f"{COOKIE_NAME}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0{secure}")]

    def _auth(self, p):
        """所有 /api/* 先解析会话：未登录一律 401。返回 (user, 是否已发响应)。"""
        if not p.startswith("/api/"):
            return None, False
        if p in ANON_PATHS or p.startswith("/api/invite/"):
            return None, False
        u = self._user()
        if not u:
            self._err("未登录或会话已失效", 401)
            return None, True
        return u, False

    def _can_write(self, proj):
        """能写返回 True；否则直接回 403/404，并返回 False。"""
        if not proj:
            self._err("课题不存在", 404)
            return False
        if not can_write_project(self._user(), proj):
            self._err("只有课题归属的学生才能修改", 403)
            return False
        return True

    @staticmethod
    def _student_id(con, raw):
        try:
            sid = int(raw)
        except (TypeError, ValueError):
            return 0
        r = one(con, "SELECT id FROM users WHERE id=? AND role='student'", (sid,))
        return r["id"] if r else 0

    # ---- 账号 ----
    def _ip(self):
        """只有本机回环代理（cloudflared/nginx）传来的 X-Forwarded-For 才可信。
        从局域网直接连进来的客户端不能靠自带头的值绕过限流。"""
        peer = (self.client_address[0] if self.client_address else "")[:60]
        if peer not in ("127.0.0.1", "::1"):
            return peer
        cf = (self.headers.get("CF-Connecting-IP") or "").strip()
        if cf:
            return cf[:60]
        xff = (self.headers.get("X-Forwarded-For") or "").split(",")[0].strip()
        return (xff or peer)[:60]

    def _csrf_ok(self):
        """挡跨站写请求：浏览器会带 Origin，只有跨站时才对不上。脚本调用不带 Origin，放行。"""
        origin = self.headers.get("Origin")
        if not origin:
            return True
        host = (self.headers.get("Host") or "").lower()
        try:
            netloc = urlparse(origin).netloc.lower()
        except Exception:
            return False
        return bool(netloc) and netloc == host

    def _audit(self, con, kind, who="", ok=True, note=""):
        try:
            run(con, "INSERT INTO auth_log(at,kind,who,ip,ok,note) VALUES(?,?,?,?,?,?)",
                (now_str(), kind, (who or "")[:80], self._ip(), 1 if ok else 0, (note or "")[:120]))
        except Exception:
            pass

    def _email_code(self, b):
        """发注册验证码。默认不打印验证码；本地调试需显式设 LABNOTE_DEBUG_CODES=1。"""
        email = (b.get("email") or "").strip().lower()
        if not EMAIL_RE.match(email):
            return self._err("邮箱格式不对")
        ip = self._ip()
        ok, wait = rate_ok("code:mail:" + email, 1, 60)
        if not ok:
            return self._err("刚发过，%d 秒后再试" % wait, 429)
        ok, wait = rate_ok("code:mailh:" + email, 5, 3600)
        if not ok:
            return self._err("这个邮箱一小时内发太多次了，稍后再试", 429)
        ok, wait = rate_ok("code:ip:" + ip, 20, 3600)
        if not ok:
            return self._err("请求太频繁，稍后再试", 429)
        code = "%06d" % secrets.randbelow(1000000)
        exp = (datetime.now() + timedelta(minutes=CODE_TTL_MIN)).strftime("%Y-%m-%d %H:%M:%S")
        con = db()
        try:
            run(con, "INSERT INTO email_codes(email,code_hash,expires,tries,sent_at,ip) VALUES(?,?,?,0,?,?) "
                     "ON CONFLICT(email) DO UPDATE SET code_hash=excluded.code_hash,"
                     " expires=excluded.expires, tries=0, sent_at=excluded.sent_at, ip=excluded.ip",
                (email, code_hash(email, code), exp, now_str(), ip))
            cfg = load_cfg()
            delivery = "console"
            if DEBUG_CODES:
                print("\n[注册验证码] %s → %s（%d 分钟内有效）"
                      % (email, code, CODE_TTL_MIN), flush=True)
                print("   （LABNOTE_DEBUG_CODES=1：仅本地调试；正式部署不要开）", flush=True)
            else:
                try:
                    send_mail(cfg, email, "LabNote · 注册验证码",
                              "你的验证码是 %s\n\n%d 分钟内有效，只能注册一次。\n"
                              "如果不是你本人操作，忽略这封邮件即可。\n\n—— LabNote"
                              % (code, CODE_TTL_MIN))
                    delivery = "smtp"
                except Exception as e:
                    self._audit(con, "email-code", email, False, "smtp: %s" % str(e)[:60])
                    run(con, "DELETE FROM email_codes WHERE email=?", (email,))
                    return self._err("发件邮箱还没配置，或发信失败；请联系导师配置 SMTP 后再注册", 503)
            self._audit(con, "email-code", email, True, delivery)
            return self._json({"ok": True, "delivery": delivery, "ttl": CODE_TTL_MIN,
                               "hint": "验证码已发到邮箱" if delivery == "smtp"
                                       else "调试模式：验证码打印在服务器终端"})
        finally:
            con.close()

    def _register_email(self, b):
        """邮箱 + 验证码自助注册：注册完直接建一个个人课题并登录。

        带邀请码就进导师的课题组，不带就是个个人空间（lab_id=0，导师看不到）。
        """
        email = normalize_email(b.get("email") or "")
        invite_code = (b.get("invite") or "").strip()
        code = (b.get("code") or "").strip()
        name = (b.get("name") or "").strip()
        pwd = b.get("password") or ""
        if not EMAIL_RE.match(email):
            return self._err("邮箱格式不对")
        if not re.match(r"^\d{6}$", code):
            return self._err("验证码是 6 位数字")
        if not (2 <= len(name) <= 24):
            return self._err("名字填 2–24 个字")
        err = validate_password(pwd)
        if err:
            return self._err(err, 400)
        err = check_consent(b)
        if err:
            return self._err(err, 400)
        ok, wait = rate_ok("reg:ip:" + self._ip(), 10, 3600)
        if not ok:
            return self._err("注册太频繁，稍后再试", 429)
        con = db()
        try:
            row = one(con, "SELECT * FROM email_codes WHERE email=?", (email,))
            if not row or (row["expires"] or "") < now_str():
                return self._err("验证码过期了，重新获取")
            if int(row["tries"] or 0) >= CODE_MAX_TRIES:
                run(con, "DELETE FROM email_codes WHERE email=?", (email,))
                return self._err("验证码错太多次，重新获取")
            if not hmac.compare_digest(row["code_hash"], code_hash(email, code)):
                run(con, "UPDATE email_codes SET tries=tries+1 WHERE email=?", (email,))
                left = CODE_MAX_TRIES - int(row["tries"] or 0) - 1
                return self._err("验证码不对，还能试 %d 次" % max(left, 0))
            if email_taken(con, email):
                return self._err("这个邮箱已经注册过了，直接登录")
            # 有邀请码就进组；邀请码无效不拦注册，按个人空间处理（前端会提示）
            lab_id, inv_note = 0, ""
            if invite_code:
                inv = one(con, "SELECT * FROM invites WHERE code=?", (invite_code,))
                err = invite_error(inv)
                if err:
                    inv_note = err
                else:
                    inviter = one(con, "SELECT lab_id FROM users WHERE id=?", (inv["created_by"],))
                    if inviter and inviter["lab_id"]:
                        lab_id = inviter["lab_id"]
            uid = create_user(con, email, name, pwd, "student",
                              consent_version=PRIVACY_VERSION, consent_at=now_str(),
                              terms_version=TERMS_VERSION, terms_at=now_str(),
                              age_confirmed=1,
                              email=email, email_verified_at=now_str())
            if lab_id:
                cur = con.execute(
                    "UPDATE invites SET used_by=?, used_at=? WHERE code=? AND used_by=0 AND revoked=0",
                    (uid, now_str(), invite_code))
                con.commit()
                if cur.rowcount == 1:
                    run(con, "UPDATE users SET lab_id=? WHERE id=?", (lab_id, uid))
                else:
                    # 并发注册时只有一个请求能消费邀请码，其余按个人空间处理。
                    lab_id = 0
                    inv_note = "邀请码刚被使用，已先创建个人空间"
            run(con, "DELETE FROM email_codes WHERE email=?", (email,))
            # 给个个人空间，别让新用户登录后看到空白
            pid = insert(con, "INSERT INTO projects(name,code,desc,owner_id,assigned_by,assigned_at,"
                              "origin_id,updated_at) VALUES(?,?,?,?,?,?,?,?)",
                         ("我的实验", "", "自己的第一个课题，可以改名或删掉", uid, 0, "",
                          uuid.uuid4().hex[:12], now_str()))
            touch_project(con, pid)
            token, _ = create_session(con, uid)
            self._set_session(token)
            self._audit(con, "register", email, True, "email")
            return self._json({"ok": True, "id": uid, "username": email, "name": name,
                               "role": "student", "project_id": pid,
                               "lab_id": lab_id, "invite_note": inv_note})
        finally:
            con.close()

    def _bootstrap_status(self):
        con = db()
        try:
            n = one(con, "SELECT COUNT(*) AS n FROM users")["n"]
            return self._json({"ok": True, "needs_setup": int(n) == 0,
                               "demo_mode": DEMO_MODE,
                               "version": APP_VERSION})
        finally:
            con.close()

    def _local_setup_ok(self):
        """首次设置只接受本机直连：不是隧道/反代转来的，Host 也必须是本机。"""
        ip = (self.client_address[0] if self.client_address else "")
        if ip not in ("127.0.0.1", "::1"):
            return False
        if any(self.headers.get(h) for h in
               ("CF-Connecting-IP", "X-Forwarded-For", "X-Real-IP", "Forwarded")):
            return False
        host = (self.headers.get("Host") or "").strip().lower()
        if host.startswith("["):
            host = host.split("]")[0] + "]"
        else:
            host = host.split(":")[0]
        if host not in ("127.0.0.1", "localhost", "::1", "[::1]"):
            return False
        if SETUP_TOKEN:
            got = (self.headers.get("X-Setup-Token") or "").strip()
            if not hmac.compare_digest(got, SETUP_TOKEN):
                return False
        return True

    def _bootstrap_first_account(self, b):
        """仅限本机回环地址、仅在空库时创建第一个账号（安装器向导调用）。"""
        if not self._local_setup_ok():
            return self._err("首次设置只允许在本机直连完成；请在本机打开设置窗口，不要通过隧道或代理操作", 403)
        if "application/json" not in (self.headers.get("Content-Type") or "").lower():
            return self._err("首次设置只接受 JSON 请求", 415)
        role = str(b.get("role") or "student").strip()
        email = normalize_email(b.get("email") or "")
        name = str(b.get("name") or "").strip()
        pwd = b.get("password") or ""
        if role not in ("pi", "student"):
            return self._err("账号类型不对")
        if not EMAIL_RE.match(email):
            return self._err("邮箱格式不对")
        if not (2 <= len(name) <= 24):
            return self._err("名字填 2–24 个字")
        err = validate_password(pwd)
        if err:
            return self._err(err, 400)
        err = check_consent(b)
        if err:
            return self._err(err, 400)
        con = db()
        try:
            if one(con, "SELECT id FROM users LIMIT 1"):
                return self._err("这个部署已经有账号了，请直接登录", 409)
            if email_taken(con, email):
                return self._err("这个邮箱已经被使用", 400)
            uid = create_user(con, email, name, pwd, role, email=email,
                              consent_version=PRIVACY_VERSION, consent_at=now_str(),
                              terms_version=TERMS_VERSION, terms_at=now_str(),
                              age_confirmed=1, is_owner=1)
            if role == "pi":
                lid = ensure_pi_lab(con, uid, name)
                run(con, "UPDATE users SET lab_id=? WHERE id=?", (lid, uid))
            else:
                _new_personal_project(con, uid)
            self._audit(con, "bootstrap", email, True, role)
            return self._json({"ok": True, "id": uid, "role": role, "email": email})
        finally:
            con.close()

    def _login(self, b):
        login = (b.get("username") or "").strip()
        pwd = b.get("password") or ""
        ip = self._ip()
        rlkey = "login:" + ip + "|" + login.lower()
        ok, wait = rate_ok(rlkey, 6, 300)
        if not ok:
            return self._err("密码错太多次，%d 秒后再试" % wait, 429)
        con = db()
        try:
            u = user_by_login(con, login)
            if not u:
                # 与真实账号走同等成本的 PBKDF2，避免用响应时间枚举账号。
                check_pwd({"salt": _DUMMY_SALT, "pwd_hash": _DUMMY_HASH}, pwd)
                self._audit(con, "login", login, False)
                return self._err("账号或密码不对", 401)
            if not check_pwd(u, pwd):
                self._audit(con, "login", login, False)
                return self._err("账号或密码不对", 401)
            if not u["active"]:
                self._audit(con, "login", login, False, "disabled")
                return self._err("这个账号已被停用，请联系导师", 403)
            _RL.pop(rlkey, None)
            token, _ = create_session(con, u["id"])
            self._set_session(token)
            self._audit(con, "login", u["email"] or u["username"], True)
            return self._json(dict(public_user(u), ok=True))
        finally:
            con.close()

    def _register(self, b):
        # 旧版“邀请码 + 自定登录名”入口已下线：统一走邮箱注册
        return self._err("账号注册已统一改为邮箱注册，请在注册页填写邮箱和验证码。", 410)

    def _smtp_ready(self):
        cfg = load_cfg()
        return bool((cfg.get("smtp_host") or "").strip()
                    and (cfg.get("smtp_user") or "").strip()
                    and (cfg.get("smtp_pass") or "").strip())

    def _password_code(self, b):
        """忘记密码：发重置验证码。无论邮箱是否存在都返回同一句提示。"""
        email = normalize_email(b.get("email") or "")
        if not EMAIL_RE.match(email):
            return self._err("邮箱格式不对")
        ip = self._ip()
        ok, wait = rate_ok("pwd:mail:" + email, 1, 60)
        if not ok:
            return self._err("刚发过，%d 秒后再试" % wait, 429)
        ok, wait = rate_ok("pwd:mailh:" + email, 5, 3600)
        if not ok:
            return self._err("这个邮箱一小时内发太多次了，稍后再试", 429)
        ok, wait = rate_ok("pwd:ip:" + ip, 20, 3600)
        if not ok:
            return self._err("请求太频繁，稍后再试", 429)
        if not self._smtp_ready() and not DEBUG_CODES:
            return self._err("发件邮箱还没配置，无法发送验证码；请联系服务器管理员重置密码。", 503)
        con = db()
        try:
            u = user_by_email(con, email)
            delivered = False
            if u and u["active"] and (u["email_verified_at"] or ""):
                code = save_account_code(con, email, "reset", u["id"], ip)
                if DEBUG_CODES:
                    print("\n[找回密码验证码] %s → %s（%d 分钟内有效）"
                          % (email, code, CODE_TTL_MIN), flush=True)
                    delivered = True
                else:
                    try:
                        send_mail(load_cfg(), email, "LabNote · 找回密码验证码",
                                  "你的找回密码验证码是 %s\n\n%d 分钟内有效；如非本人操作请忽略。\n"
                                  "—— LabNote" % (code, CODE_TTL_MIN))
                        delivered = True
                    except Exception:
                        run(con, "DELETE FROM account_codes WHERE email=? AND purpose='reset'", (email,))
                        self._audit(con, "password-code", email, False, "smtp")
                        return self._err("验证码发送失败；请稍后重试或联系服务器管理员。", 503)
            self._audit(con, "password-code", email, True, "sent" if delivered else "ignored")
            return self._json({"ok": True, "ttl": CODE_TTL_MIN,
                               "hint": "如果该邮箱已注册，验证码已发送，10 分钟内有效。"})
        finally:
            con.close()

    def _password_reset(self, b):
        """用邮箱验证码重置密码；重置后踢掉该账号全部旧会话。"""
        email = normalize_email(b.get("email") or "")
        code = str(b.get("code") or "").strip()
        pwd = b.get("password") or ""
        if not EMAIL_RE.match(email):
            return self._err("邮箱格式不对")
        if not re.match(r"^\d{6}$", code):
            return self._err("验证码是 6 位数字")
        err = validate_password(pwd)
        if err:
            return self._err(err, 400)
        con = db()
        try:
            u = user_by_email(con, email)
            if not u or not (u["email_verified_at"] or ""):
                return self._err("验证码无效或已过期，请重新获取", 400)
            ok, msg = check_account_code(con, email, "reset", code, consume=True)
            if not ok:
                return self._err(msg, 400)
            salt, h = make_password(pwd)
            run(con, "UPDATE users SET pwd_hash=?, salt=? WHERE id=?", (h, salt, u["id"]))
            run(con, "DELETE FROM sessions WHERE user_id=?", (u["id"],))
            self._audit(con, "password-reset", email, True)
            return self._json({"ok": True})
        finally:
            con.close()

    def _account_email_code(self, con, u, b):
        """登录后绑定/修改邮箱：先给目标邮箱发验证码。"""
        email = normalize_email(b.get("email") or "")
        if not EMAIL_RE.match(email):
            return self._err("邮箱格式不对")
        if email_taken(con, email, u["id"]):
            return self._err("这个邮箱已被其他账号使用")
        ip = self._ip()
        ok, wait = rate_ok("bind:mail:" + email + ":" + str(u["id"]), 1, 60)
        if not ok:
            return self._err("刚发过，%d 秒后再试" % wait, 429)
        if not self._smtp_ready() and not DEBUG_CODES:
            return self._err("发件邮箱还没配置，无法发送验证码。", 503)
        code = save_account_code(con, email, "verify", u["id"], ip)
        if DEBUG_CODES:
            print("\n[邮箱验证码] %s → %s（%d 分钟内有效）"
                  % (email, code, CODE_TTL_MIN), flush=True)
        else:
            try:
                send_mail(load_cfg(), email, "LabNote · 邮箱验证码",
                          "你的邮箱验证码是 %s\n\n%d 分钟内有效；如非本人操作请忽略。\n"
                          "—— LabNote" % (code, CODE_TTL_MIN))
            except Exception:
                run(con, "DELETE FROM account_codes WHERE email=? AND purpose='verify'", (email,))
                return self._err("验证码发送失败；请检查发件邮箱设置后重试。", 503)
        self._audit(con, "email-code", email, True, "bind")
        return self._json({"ok": True, "ttl": CODE_TTL_MIN,
                           "hint": "验证码已发送，10 分钟内有效。"})

    def _account_email_bind(self, con, u, b):
        email = normalize_email(b.get("email") or "")
        code = str(b.get("code") or "").strip()
        if not EMAIL_RE.match(email):
            return self._err("邮箱格式不对")
        if not re.match(r"^\d{6}$", code):
            return self._err("验证码是 6 位数字")
        if email_taken(con, email, u["id"]):
            return self._err("这个邮箱已被其他账号使用")
        ok, msg = check_account_code(con, email, "verify", code, consume=True)
        if not ok:
            return self._err(msg, 400)
        run(con, "UPDATE users SET email=?, email_verified_at=? WHERE id=?",
            (email, now_str(), u["id"]))
        self._audit(con, "email-bind", email, True)
        return self._json({"ok": True, "email": email, "email_verified": True})

    def _update_check(self):
        """查询 GitHub 上的版本信息；只取元数据，不上传任何本地数据。"""
        import urllib.request
        current = APP_VERSION
        cached = getattr(self.server, "_update_cache", None)
        if cached and time.time() - cached[0] < 6 * 3600:
            info = cached[1]
        else:
            try:
                req = urllib.request.Request(
                    UPDATE_INFO_URL, headers={"User-Agent": "LabNote/" + current})
                with urllib.request.urlopen(req, timeout=4) as r:
                    info = json.loads(r.read().decode("utf-8"))
                if not isinstance(info, dict) or not info.get("version"):
                    raise ValueError("bad version json")
            except Exception:
                return self._err("检查更新失败（网络不可用或仓库暂未发布版本信息）", 502)
            self.server._update_cache = (time.time(), info)
        def parse(v):
            try:
                return tuple(int(x) for x in str(v).strip().lstrip("vV").split("."))
            except Exception:
                return (0,)
        latest = info.get("version") or ""
        return self._json({"ok": True, "current": current, "latest": latest,
                           "update": parse(latest) > parse(current),
                           "notes": info.get("notes") or "",
                           "url": info.get("url") or "https://github.com/Crazycumin/LabNote/releases"})

    def _accept_terms(self, con, u, b):
        err = check_consent(b)
        if err:
            return self._err(err, 400)
        now = now_str()
        run(con, "UPDATE users SET consent_version=?, consent_at=?, terms_version=?,"
                 " terms_at=?, age_confirmed=1 WHERE id=?",
            (PRIVACY_VERSION, now, TERMS_VERSION, now, u["id"]))
        self._audit(con, "terms-accept", u["email"] or u["username"], True)
        return self._json(dict(public_user(u), ok=True))

    def _change_password(self, con, u, b):
        old = b.get("old") or ""
        new = b.get("new") or ""
        if not check_pwd(u, old):
            return self._err("原密码不对", 400)
        err = validate_password(new)
        if err:
            return self._err(err, 400)
        salt, h = make_password(new)
        run(con, "UPDATE users SET pwd_hash=?, salt=? WHERE id=?", (h, salt, u["id"]))
        run(con, "DELETE FROM sessions WHERE user_id=? AND token<>?", (u["id"], self._cookie_token()))
        return self._json({"ok": True})

    def _delete_account(self, con, u, b):
        if u["role"] == "pi":
            return self._err("导师账号不能在这里注销；请先转移/停用课题组。", 403)
        if (b.get("confirm") or "").strip() != "注销":
            return self._err("请输入「注销」两个字确认", 400)
        if not check_pwd(u, b.get("password") or ""):
            return self._err("密码不对", 400)
        err = delete_account(con, u)
        if err:
            return self._err(err, 400)
        self._clear_session()
        return self._json({"ok": True})

    # ---- 导师侧 ----
    def _assign(self, con, u, b):
        name = (b.get("name") or "").strip()
        if not name:
            return self._err("课题名不能为空")
        desc = (b.get("desc") or "").strip()
        raw = b.get("student_ids") or []
        if not isinstance(raw, list):
            raw = []
        ids = []
        for x in raw:
            try:
                x = int(x)
            except (TypeError, ValueError):
                continue
            if x not in ids:
                ids.append(x)
        if not ids:
            return self._err("至少选一位同学")
        marks = ",".join("?" * len(ids))
        found = rows(con, f"SELECT id,name FROM users WHERE role='student' AND id IN ({marks})", ids)
        if len(found) != len(ids):
            return self._err("有学生不存在或不是学生账号")
        origin = uuid.uuid4().hex[:12]
        now = now_str()
        made = []
        for s in sorted(found, key=lambda r: r["id"]):
            pid = insert(con,
                         "INSERT INTO projects(name,code,desc,owner_id,assigned_by,assigned_at,"
                         "origin_id,updated_at) VALUES(?,?,?,?,?,?,?,?)",
                         (name, "", desc, s["id"], u["id"], now, origin, now))
            made.append({"id": pid, "owner_id": s["id"], "owner": s["name"]})
        return self._json({"ok": True, "origin_id": origin, "count": len(made), "projects": made})

    def _make_invite(self, con, u):
        code = gen_invite_code()
        expires = (datetime.now() + timedelta(days=7)).strftime("%Y-%m-%d %H:%M:%S")
        insert(con, "INSERT INTO invites(code,created_by,expires) VALUES(?,?,?)",
               (code, u["id"], expires))
        host = self.headers.get("Host") or ("127.0.0.1:%d" % self.server.server_port)
        scheme = "https" if self._behind_https() else "http"   # 走隧道时链接也要是 https
        return self._json({"ok": True, "code": code,
                           "url": "%s://%s/join?code=%s" % (scheme, host, code),
                           "expires": expires})

    def _member_update(self, con, mid, b):
        target = one(con, "SELECT * FROM users WHERE id=?", (mid,))
        if not target:
            return self._err("账号不存在", 404)
        if target["role"] != "student":
            return self._err("只能停用学生账号", 403)
        try:
            active = 1 if int(b.get("active") or 0) else 0
        except (TypeError, ValueError):
            active = 1 if b.get("active") else 0
        run(con, "UPDATE users SET active=? WHERE id=?", (active, mid))
        if not active:
            run(con, "DELETE FROM sessions WHERE user_id=?", (mid,))
        return self._json({"ok": True, "id": mid, "active": active})

    def _create_project(self, con, u, b):
        name = (b.get("name") or "").strip()
        if not name:
            return self._err("项目名不能为空")
        now = now_str()
        if u["role"] == "pi":
            owner = self._student_id(con, b.get("owner_id"))
            if not owner:
                return self._err("导师建课题要指定学生（或直接用「下发课题」）")
            pid = insert(con, "INSERT INTO projects(name,code,desc,owner_id,assigned_by,assigned_at,"
                              "origin_id,updated_at) VALUES(?,?,?,?,?,?,?,?)",
                         (name, b.get("code", ""), b.get("desc", ""), owner, u["id"],
                          now, uuid.uuid4().hex[:12], now))
            touch_project(con, pid)
            return self._json({"ok": True, "id": pid, "owner_id": owner})
        pid = insert(con, "INSERT INTO projects(name,code,desc,owner_id,assigned_by,assigned_at,"
                          "origin_id,updated_at) VALUES(?,?,?,?,?,?,?,?)",
                     (name, b.get("code", ""), b.get("desc", ""), u["id"], 0, "", "", now))
        touch_project(con, pid)
        return self._json({"ok": True, "id": pid})

    def _static(self, path):
        if path in ("/", ""):
            path = "/index.html"
        rel = os.path.normpath(path.lstrip("/"))
        full = os.path.join(STATIC_DIR, rel)
        if not os.path.abspath(full).startswith(os.path.abspath(STATIC_DIR)) or not os.path.isfile(full):
            return self._send(404, "not found", "text/plain; charset=utf-8")
        ext = os.path.splitext(full)[1].lower()
        ctype = {".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8",
                 ".css": "text/css; charset=utf-8", ".svg": "image/svg+xml",
                 ".png": "image/png", ".ico": "image/x-icon"}.get(ext, "application/octet-stream")
        with open(full, "rb") as f:
            self._send(200, f.read(), ctype)

    def do_GET(self):
        u_ = urlparse(self.path)
        p = u_.path
        if p == "/favicon.ico":
            return self._send(204, b"", "image/x-icon")
        if p in ("/join", "/join/"):
            # 注册页和主页面是同一个单页应用，路由在前端做
            return self._static("/index.html")
        if p == "/api/bootstrap/status":
            return self._bootstrap_status()
        m = re.match(r"^/api/invite/([A-Za-z0-9_-]{1,64})$", p)
        if m:
            inv = get_invite(m.group(1))
            err = invite_error(inv)
            if err:
                return self._err(err, 404)
            return self._json({"ok": True, "expires": inv["expires"]})
        u, stop = self._auth(p)
        if stop:
            return
        if p == "/api/me":
            out = dict(public_user(u), ok=True)
            out["version"] = APP_VERSION
            out["demo_mode"] = DEMO_MODE
            con = db()
            try:
                out["lab_name"] = lab_name(con, out.get("lab_id") or 0)
            finally:
                con.close()
            return self._json(out)
        if p == "/api/update-check":
            return self._update_check()
        if p == "/api/state":
            if u["role"] != "student":
                return self._err("导师没有实验明细视图，请用总览", 403)
            return self._json(build_state(u))
        if p == "/api/export.md":
            if u["role"] != "student":
                return self._err("导师不可导出实验明细", 403)
            return self._send(200, export_md(u), "text/markdown; charset=utf-8")
        if p == "/api/search":
            if u["role"] != "student":
                return self._err("导师没有明细检索", 403)
            qs = parse_qs(u_.query)
            return self._json(search(qs.get("q", [""])[0], u["id"],
                                     qs.get("outcome", [""])[0], u))
        if p == "/api/settings":
            con2 = db()
            try:
                return self._json(cfg_public(u["id"], con2))
            finally:
                con2.close()
        if p == "/api/manuals":
            qs = parse_qs(u_.query)
            q = qs.get("q", [""])[0].strip()
            con = db()
            try:
                sc, sa = scope_sql(u)
                if q:
                    ms = rows(con, f"SELECT * FROM manuals WHERE {sc} AND (title LIKE ? OR brand LIKE ?"
                                   f" OR text LIKE ?) ORDER BY id DESC", sa + ("%" + q + "%",) * 3)
                else:
                    ms = rows(con, f"SELECT * FROM manuals WHERE {sc} ORDER BY id DESC", sa)
                for m in ms:
                    manual_brief(con, m)
                    m.pop("text", None)
            finally:
                con.close()
            return self._json({"manuals": ms})
        m = re.match(r"^/api/manuals/(\d+)$", p)
        if m:
            mid = int(m.group(1))
            con = db()
            try:
                sc, sa = scope_sql(u)
                man = one(con, f"SELECT * FROM manuals WHERE id=? AND {sc}", (mid,) + sa)
                if not man:
                    return self._err("说明书不存在", 404)
                man["sections"] = rows(con, "SELECT idx,heading,body FROM manual_sections"
                                              " WHERE manual_id=? ORDER BY idx", (mid,))
                man["pages"] = rows(con, "SELECT idx,w,h FROM manual_pages WHERE manual_id=?"
                                          " ORDER BY idx", (mid,))
                try:
                    man["ai"] = json.loads(man.get("ai_json") or "{}") or {}
                except (ValueError, TypeError):
                    man["ai"] = {}
                try:
                    man["tr"] = json.loads(man.get("tr_json") or "{}") or {}
                except (ValueError, TypeError):
                    man["tr"] = {}
                man.pop("text", None)
                man.pop("ai_json", None)
                man.pop("tr_json", None)
            finally:
                con.close()
            return self._json({"manual": man})
        m = re.match(r"^/api/manuals/(\d+)/page/(\d+)$", p)
        if m:
            mid, idx = int(m.group(1)), int(m.group(2))
            con = db()
            try:
                sc, sa = scope_sql(u)
                man = one(con, f"SELECT id FROM manuals WHERE id=? AND {sc}", (mid,) + sa)
                pg = one(con, "SELECT * FROM manual_pages WHERE manual_id=? AND idx=?", (mid, idx)) if man else None
            finally:
                con.close()
            if not pg:
                return self._err("这一页不存在", 404)
            fp = os.path.join(DOCS_DIR, os.path.basename(pg["file"]))
            if not os.path.isfile(fp):
                return self._err("照片文件丢了", 404)
            ext = os.path.splitext(fp)[1].lower()
            ctype = {".jpg": "image/jpeg", ".png": "image/png",
                     ".webp": "image/webp"}.get(ext, "application/octet-stream")
            with open(fp, "rb") as f:
                return self._send(200, f.read(), ctype, "private, max-age=86400")
        m = re.match(r"^/api/manuals/(\d+)/file$", p)
        if m:
            mid = int(m.group(1))
            con = db()
            try:
                sc, sa = scope_sql(u)
                man = one(con, f"SELECT file,ext,title FROM manuals WHERE id=? AND {sc}", (mid,) + sa)
            finally:
                con.close()
            if not man or not man["file"]:
                return self._err("这本说明书没有原件（预置示例只有文字）", 404)
            fp = os.path.join(DOCS_DIR, os.path.basename(man["file"]))
            if not os.path.isfile(fp):
                return self._err("原件文件丢了", 404)
            ctype = {"pdf": "application/pdf", "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                     "txt": "text/plain; charset=utf-8", "md": "text/markdown; charset=utf-8",
                     "jpg": "image/jpeg", "png": "image/png", "webp": "image/webp"}.get(
                         (man["ext"] or "").lower(), "application/octet-stream")
            with open(fp, "rb") as f:
                return self._send(200, f.read(), ctype, "private, max-age=86400")
        m = re.match(r"^/api/media/(\d+)$", p)
        if m:
            mid = int(m.group(1))
            con = db()
            try:
                row = one(con, "SELECT * FROM media WHERE id=?", (mid,))
                proj = project_of_experiment(con, row["experiment_id"]) if row else None
            finally:
                con.close()
            if not row:
                return self._err("图片不存在", 404)
            if not proj or not can_read_media(u, proj):
                return self._err("无权查看这张图", 403)
            use_thumb = parse_qs(u_.query).get("t", ["0"])[0] == "1"
            fname = (row["thumb"] if use_thumb and row["thumb"] else row["file"])
            fp = os.path.join(MEDIA_DIR, os.path.basename(fname))
            if not os.path.isfile(fp):
                return self._err("文件丢了（data/media 下找不到）", 404)
            ext = os.path.splitext(fp)[1].lower()
            ctype = {".jpg": "image/jpeg", ".png": "image/png",
                     ".webp": "image/webp"}.get(ext, "application/octet-stream")
            with open(fp, "rb") as f:
                return self._send(200, f.read(), ctype, "private, max-age=86400")
        if p == "/api/overview":
            if u["role"] != "pi":
                return self._err("只有导师可以看全组总览", 403)
            return self._json(overview(u["lab_id"] or 0))
        m = re.match(r"^/api/overview/(\d+)$", p)
        if m:
            if u["role"] != "pi":
                return self._err("只有导师可以看全组总览", 403)
            pid = int(m.group(1))
            con = db()
            try:
                proj = one(con, "SELECT * FROM projects WHERE id=?", (pid,))
            finally:
                con.close()
            if not proj or not can_read_project(u, proj):
                return self._err("课题不存在或无权查看", 404)
            d = overview_project(pid)
            if not d:
                return self._err("课题不存在", 404)
            return self._json(d)
        if p == "/api/members":
            if u["role"] != "pi":
                return self._err("只有导师可以管理成员", 403)
            return self._json(members(u["lab_id"] or 0))
        return self._static(p)

    def do_POST(self):
        p = urlparse(self.path).path
        if not self._csrf_ok():
            return self._err("请求来源不对，刷新页面再试", 403)
        anon_paths = ("/api/login", "/api/register", "/api/auth/email-code",
                      "/api/auth/password-code", "/api/auth/password-reset",
                      "/api/register/email", "/api/bootstrap")
        try:
            b = self._body(ANON_BODY_BYTES if p in anon_paths else MAX_BODY_BYTES)
        except BodyTooLarge:
            return self._err("请求体太大了", 413)
        if p == "/api/login":
            return self._login(b)
        if p == "/api/register":
            return self._register(b)
        if p == "/api/auth/email-code":
            return self._email_code(b)
        if p == "/api/auth/password-code":
            return self._password_code(b)
        if p == "/api/auth/password-reset":
            return self._password_reset(b)
        if p == "/api/register/email":
            return self._register_email(b)
        if p == "/api/bootstrap":
            return self._bootstrap_first_account(b)
        u, stop = self._auth(p)
        if stop:
            return
        con = db()
        try:
            if p == "/api/logout":
                tok = self._cookie_token()
                if tok:
                    run(con, "DELETE FROM sessions WHERE token=?", (tok,))
                self._clear_session()
                return self._json({"ok": True})

            if p == "/api/password":
                return self._change_password(con, u, b)

            if p == "/api/accept-terms":
                return self._accept_terms(con, u, b)

            if p == "/api/account/email-code":
                return self._account_email_code(con, u, b)

            if p == "/api/account/email":
                return self._account_email_bind(con, u, b)

            if p == "/api/account/delete":
                return self._delete_account(con, u, b)

            if p == "/api/report/pptx":
                if u["role"] != "student":
                    return self._err("组会 PPT 只从学生的实验记录生成", 403)
                try:
                    data, fname = build_report_pptx(
                        con, u,
                        scope=str(b.get("scope") or "week"),
                        frm=str(b.get("from") or ""),
                        to=str(b.get("to") or ""),
                        photos=bool(b.get("photos", True)))
                except RuntimeError as e:
                    return self._err(str(e), 400)
                except Exception as e:
                    return self._err("生成失败：" + str(e)[:120], 500)
                self._extra_headers = [
                    ("Content-Disposition", "attachment; filename=\"report.pptx\"; filename*=UTF-8''" +
                     urllib.parse.quote(fname)),
                ]
                return self._send(200, data, "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                                  cache="no-store")

            if p == "/api/join":
                code = (b.get("code") or "").strip()
                cur = one(con, "SELECT lab_id FROM users WHERE id=?", (u["id"],))
                if cur and cur["lab_id"]:
                    return self._err("你已经在课题组里了", 400)
                inv = one(con, "SELECT * FROM invites WHERE code=?", (code,))
                err = invite_error(inv)
                if err:
                    return self._err(err, 400)
                inviter = one(con, "SELECT lab_id FROM users WHERE id=?", (inv["created_by"],))
                if not inviter or not inviter["lab_id"]:
                    return self._err("这个邀请码没有对应的课题组", 400)
                cur = con.execute(
                    "UPDATE invites SET used_by=?, used_at=? WHERE code=? AND used_by=0 AND revoked=0",
                    (u["id"], now_str(), code))
                con.commit()
                if cur.rowcount != 1:
                    return self._err("这个邀请码已经被使用了", 400)
                run(con, "UPDATE users SET lab_id=? WHERE id=?", (inviter["lab_id"], u["id"]))
                return self._json({"ok": True, "lab_id": inviter["lab_id"]})

            if p == "/api/plan":
                if u["role"] != "student":
                    return self._err("导师不能安排实验", 403)
                text = (b.get("text") or "").strip()
                if not text:
                    return self._err("说点什么，比如「明天做 PCR、胶回收」")
                if not ai_consent_ok(con, u):
                    return self._err("请先在设置里阅读并确认 AI 使用告知", 428)
                note = ""
                heard = text
                if cfg_for(u["id"], con).get("mode", "off") != "off":
                    try:
                        sc, sa = personal_scope_sql(u)
                        tpl_names = [t["name"] for t in
                                     rows(con, f"SELECT name FROM templates WHERE {sc} ORDER BY uses DESC, id DESC", sa)]
                        fixed = ai_fix_plan_text(text, tpl_names, cfg=cfg_for(u["id"], con))
                        if fixed and fixed != text:
                            text = fixed
                    except AIError:
                        pass                    # 纠错失败不影响主流程
                    try:
                        res, code = ai_plan(con, text, u)
                        res["source"] = "ai"
                        if text != heard:
                            res["heard"] = heard
                            res["text"] = text
                        return self._json(res, code)
                    except AIError as e:
                        note = str(e)
                res, code = plan_experiments(con, text, b.get("phase_id"), b.get("goal_id"),
                                             u["id"], viewer=u)
                res["source"] = "rules"
                if note:
                    res["note"] = note
                return self._json(res, code)

            if p == "/api/parse-note":
                text = b.get("text") or ""
                mode = str(b.get("mode") or "").strip()
                if not ai_consent_ok(con, u):
                    return self._err("请先在设置里阅读并确认 AI 使用告知", 428)
                note = ""
                if cfg_for(u["id"], con).get("mode", "off") != "off":
                    try:
                        steps = ai_parse_note(text, cfg=cfg_for(u["id"], con))
                        return self._json({"steps": steps, "source": "ai",
                                           "mode": mode or "paste"})
                    except AIError as e:
                        note = str(e)
                if mode in ("docx", "pdf", "image", "text"):
                    heads = list(b.get("headings") or [])
                    if b.get("title"):
                        heads.append(str(b["title"]))
                    steps = parse_doc_note(text, heads, merge=(mode in ("pdf", "image")))
                else:
                    steps = parse_note(text)
                out = {"steps": steps, "source": "rules", "mode": mode or "paste"}
                if note:
                    out["note"] = note
                return self._json(out)

            if p == "/api/extract":
                name = str(b.get("name") or "").strip()[:120]
                raw = b.get("data") or ""
                if not isinstance(raw, str) or not raw:
                    return self._err("没收到文件内容")
                if len(raw) > DOC_MAX_B64:
                    return self._err(f"文件太大了，上限 {DOC_MAX_BYTES // (1024 * 1024)} MB")
                try:
                    data = base64.b64decode(raw, validate=False)
                except (binascii.Error, ValueError):
                    return self._err("文件内容不完整（base64 解码失败），重新选一次")
                if len(data) > DOC_MAX_BYTES:
                    return self._err(f"文件太大了，上限 {DOC_MAX_BYTES // (1024 * 1024)} MB")
                if not data:
                    return self._err("文件是空的")
                try:
                    r = _read_doc(name, data)
                except ValueError as e:
                    return self._err(str(e))
                return self._json(r)

            if p == "/api/vision":
                if not ai_consent_ok(con, u):
                    return self._err("请先在设置里阅读并确认 AI 使用告知", 428)
                raw = b.get("data") or ""
                if not isinstance(raw, str) or not raw:
                    return self._err("没收到图片")
                if len(raw) > DOC_MAX_B64:
                    return self._err(f"图片太大了，上限 {DOC_MAX_BYTES // (1024 * 1024)} MB")
                try:
                    data = base64.b64decode(raw, validate=False)
                except (binascii.Error, ValueError):
                    return self._err("图片内容不完整（base64 解码失败），重新选一次")
                kind = docparse.image_kind(data) if docparse else ""
                if not kind:
                    return self._err("这不是一张能识别的图片（支持 JPG / PNG / WebP / BMP）")
                if kind == "heic":
                    return self._err("HEIC 图片大模型也读不了，请在相册里存成 JPEG 再传")
                cfg = cfg_for(u["id"], con)
                if cfg.get("mode", "off") == "off":
                    return self._err("AI 没开。大模型识图需要先在你的设置里打开 AI 并填好接口。")
                if cfg.get("ocr_engine", "auto") == "off":
                    return self._err("识别引擎被关掉了，去设置里打开")
                mime = {"jpeg": "image/jpeg", "png": "image/png", "webp": "image/webp",
                        "bmp": "image/bmp", "gif": "image/gif",
                        "tiff": "image/tiff"}.get(kind, "image/jpeg")
                try:
                    steps, title, measured = ai_parse_image(
                        base64.b64encode(data).decode("ascii"), mime, cfg=cfg_for(u["id"], con))
                except AIError as e:
                    return self._err("大模型识别失败：" + str(e), 502)
                return self._json({"steps": steps, "title": title, "measured": measured,
                                   "source": "ai", "engine": "vision"})

            if p == "/api/ai/models":
                if DEMO_MODE:
                    return self._err("演示环境不开放 AI；请在本地安装版体验。", 403)
                # 纯本地：问 Ollama 要本机模型列表（GET {base}/api/tags）
                if b.get("ollama"):
                    obase = str(b.get("ollama_base") or "").strip().rstrip("/")
                    if not obase.startswith("http"):
                        obase = "http://" + obase
                    obase = safe_ai_base(obase, allow_loopback=True)
                    if not obase:
                        return self._err("Ollama 地址只能是本机回环地址（127.0.0.1/localhost）", 400)
                    try:
                        req = urllib.request.Request(obase + "/api/tags")
                        with _ai_open(req, 8) as r:
                            data = json.loads(r.read().decode("utf-8", "replace"))
                        names = [m.get("name") for m in (data.get("models") or []) if m.get("name")]
                    except Exception as e:
                        msg = str(e)
                        if "10061" in msg or "refused" in msg.lower() or "Connection" in msg:
                            return self._err("连不上这个 Ollama 地址。确认：① Ollama 正在运行；② 地址填的是运行本服务这台电脑上的地址（默认 127.0.0.1:11434）。", 502)
                        return self._err("读 Ollama 模型列表失败：%s" % msg[:80], 502)
                    if not names:
                        return self._err("Ollama 装了但还没有模型，先执行 ollama pull qwen2.5:7b", 502)
                    return self._json({"models": sorted(names), "count": len(names)})
                base = safe_ai_base(str(b.get("api_base") or "").strip().rstrip("/"))
                if not base:
                    return self._err("API 地址必须是公网 http(s) 地址；本机/内网地址请使用 Ollama 模式", 400)
                cfg = cfg_for(u["id"], con)
                mine = load_user_ai(con, u["id"]) or {}
                configured_base = str(mine.get("api_base") or cfg.get("api_base") or "").rstrip("/")
                key = str(b.get("api_key") or "").strip()
                if not key or "*" in key:          # 界面上显示的是打码值，只有地址与已保存配置一致时才用存下来的真 Key
                    key = (cfg.get("api_key") or "") if base.rstrip("/") == configured_base else ""
                if not key:
                    return self._err("先填这个地址对应的 API Key 再扫描", 400)
                try:
                    ids = list_models(base, key)
                except AIError as e:
                    return self._err(str(e), 502)
                if not ids:
                    return self._err("这个地址没有返回模型列表，直接手填模型名吧", 502)
                return self._json({"models": ids, "count": len(ids)})

            if p == "/api/settings":
                if DEMO_MODE:
                    return self._err("演示环境不开放 AI 与服务器级设置；如需体验 AI，请在本地安装版中配置您自己的 Key。", 403)
                # ---- AI 设置：每个账号自己一份 ----
                ai_fields = {}
                for k in ("mode", "api_base", "model", "ollama_base", "ollama_model"):
                    if k in b:
                        ai_fields[k] = str(b[k] or "").strip()
                if ai_fields.get("api_base") and not safe_ai_base(ai_fields["api_base"]):
                    return self._err("API 地址必须是公网 http(s) 地址；本机/内网地址请使用 Ollama 模式", 400)
                if ai_fields.get("ollama_base") and not safe_ai_base(ai_fields["ollama_base"], allow_loopback=True):
                    return self._err("Ollama 地址只能是本机回环地址（127.0.0.1/localhost）", 400)
                if "api_key" in b or b.get("clear_key"):
                    k2 = str(b.get("api_key") or "").strip()
                    if k2 and "*" not in k2:
                        ai_fields["api_key"] = k2
                    elif b.get("clear_key") or not k2:
                        ai_fields["api_key"] = ""
                if b.get("ai_consent") is True:
                    ai_fields["ai_consent_at"] = now_str()
                if ai_fields:
                    save_user_ai(con, u["id"], ai_fields)
                # ---- 服务器级设置（OCR / 发件邮箱）：只有导师能改 ----
                server_wanted = any(k in b for k in ("ocr_engine", "smtp_host", "smtp_port",
                                                     "smtp_user", "smtp_from", "smtp_pass", "clear_smtp"))
                if not server_wanted:
                    return self._json(cfg_public(u["id"], con))
                if u["role"] != "pi" and not (u["is_owner"] if "is_owner" in u.keys() else 0):
                    return self._err("发件邮箱和 OCR 是服务器级设置，只有导师或部署者能改", 403)
                cfg = load_cfg()
                if str(b.get("ocr_engine") or "").strip() in ("auto", "local", "vision", "off"):
                    cfg["ocr_engine"] = str(b["ocr_engine"]).strip()
                # 发件邮箱（QQ/163 授权码）——只有导师能改，避免学生换掉
                for k in ("smtp_host", "smtp_user", "smtp_from"):
                    if k in b:
                        cfg[k] = str(b[k] or "").strip()
                if "smtp_port" in b:
                    try:
                        cfg["smtp_port"] = int(b["smtp_port"] or 465)
                    except (TypeError, ValueError):
                        cfg["smtp_port"] = 465
                smtp_pwd = str(b.get("smtp_pass") or "").strip()
                if smtp_pwd and "*" not in smtp_pwd:
                    cfg["smtp_pass"] = smtp_pwd
                elif b.get("clear_smtp"):
                    cfg["smtp_pass"] = ""
                save_cfg(cfg)
                return self._json(cfg_public(u["id"], con))

            if p == "/api/ai/test":
                if DEMO_MODE:
                    return self._err("演示环境不开放 AI；请在本地安装版体验。", 403)
                if not ai_consent_ok(con, u):
                    return self._err("请先在设置里阅读并确认 AI 使用告知", 428)
                try:
                    ai_ping(cfg_for(u["id"], con))
                    return self._json({"ok": True, "msg": "连通，模型返回正常"})
                except AIError as e:
                    return self._json({"ok": False, "msg": str(e)})

            if p == "/api/manuals/photos":
                imgs = b.get("images") or []
                if not isinstance(imgs, list) or not imgs:
                    return self._err("没收到照片")
                if len(imgs) > 12:
                    return self._err("一次最多 12 张，先传最重要的几页")
                os.makedirs(DOCS_DIR, exist_ok=True)
                pages = []
                for it in imgs:
                    raw = it.get("data") if isinstance(it, dict) else it
                    if not isinstance(raw, str) or not raw:
                        continue
                    try:
                        data = base64.b64decode(raw, validate=False)
                    except (binascii.Error, ValueError):
                        continue
                    if not data or len(data) > MEDIA_MAX_BYTES:
                        continue
                    ext = img_ext(data)
                    if not ext:
                        continue
                    fname = "pg-" + uuid.uuid4().hex + "." + ext
                    with open(os.path.join(DOCS_DIR, fname), "wb") as f:
                        f.write(data)
                    pages.append((fname, int((it or {}).get("w") or 0) if isinstance(it, dict) else 0,
                                  int((it or {}).get("h") or 0) if isinstance(it, dict) else 0))
                if not pages:
                    return self._err("这些文件不是能识别的图片（JPG / PNG / WebP）")
                # 本机 OCR：给搜索用，也给 AI 当线索
                texts = []
                if docparse is not None and docparse.ocr_available():
                    for fname, _w, _h in pages:
                        try:
                            with open(os.path.join(DOCS_DIR, fname), "rb") as f:
                                t, _info = docparse.ocr_image(f.read())
                            if t.strip():
                                texts.append(t.strip())
                        except Exception:
                            pass
                text = "\n\n".join(texts)
                title = str(b.get("title") or "").strip()[:120] or ("拍照说明书 " + date.today().isoformat())
                brand = str(b.get("brand") or "").strip()[:40] or detect_brand(text)
                mid = insert(con,
                             "INSERT INTO manuals(title,brand,category,kind,ext,file,text,chars,"
                             "size,uploaded_by,scope_id) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                             (clean_title(title, brand)[:120], brand[:40], "拍照", "photo", "jpg", "",
                              text, len(text), sum(os.path.getsize(os.path.join(DOCS_DIR, p[0]))
                                                   for p in pages), u["id"], current_scope(u)))
                for i, (fname, w, h) in enumerate(pages, 1):
                    insert(con, "INSERT INTO manual_pages(manual_id,idx,file,w,h) VALUES(?,?,?,?,?)",
                           (mid, i, fname, w, h))
                secs = split_sections(text, drop_first=title) if text.strip() else []
                for i, (h, body) in enumerate(secs):
                    insert(con, "INSERT INTO manual_sections(manual_id,idx,heading,body) VALUES(?,?,?,?)",
                           (mid, i, h, body))
                return self._json({"ok": True, "id": mid, "title": clean_title(title, brand)[:120],
                                   "pages": len(pages), "sections": len(secs), "chars": len(text)})

            if p == "/api/manuals":
                name = str(b.get("name") or "").strip()[:160]
                raw = b.get("data") or ""
                if not isinstance(raw, str) or not raw:
                    return self._err("没收到文件内容")
                if len(raw) > DOC_MAX_B64:
                    return self._err(f"文件太大了，上限 {DOC_MAX_BYTES // (1024 * 1024)} MB")
                try:
                    data = base64.b64decode(raw, validate=False)
                except (binascii.Error, ValueError):
                    return self._err("文件内容不完整（base64 解码失败），重新选一次")
                if len(data) > DOC_MAX_BYTES:
                    return self._err(f"文件太大了，上限 {DOC_MAX_BYTES // (1024 * 1024)} MB")
                # 万一选进来的是图片：走拍照那条路（一页照片），别做成半拉子手册
                if img_ext(data):
                    os.makedirs(DOCS_DIR, exist_ok=True)
                    fname = "pg-" + uuid.uuid4().hex + "." + img_ext(data)
                    with open(os.path.join(DOCS_DIR, fname), "wb") as f:
                        f.write(data)
                    text = ""
                    if docparse is not None and docparse.ocr_available():
                        try:
                            text, _info = docparse.ocr_image(data)
                            text = text.strip()
                        except Exception:
                            text = ""
                    title = str(b.get("title") or "").strip()[:120] or (os.path.splitext(os.path.basename(name))[0] or "拍照说明书")
                    brand = str(b.get("brand") or "").strip()[:40] or detect_brand(text)
                    mid = insert(con,
                                 "INSERT INTO manuals(title,brand,category,kind,ext,file,text,chars,"
                                 "size,uploaded_by,scope_id) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                                 (clean_title(title, brand)[:120], brand[:40], "拍照", "photo", "jpg", "",
                                  text, len(text), len(data), u["id"], current_scope(u)))
                    insert(con, "INSERT INTO manual_pages(manual_id,idx,file,w,h) VALUES(?,?,?,?,?)",
                           (mid, 1, fname, 0, 0))
                    secs = split_sections(text, drop_first=title) if text.strip() else []
                    for i, (h, body) in enumerate(secs):
                        insert(con, "INSERT INTO manual_sections(manual_id,idx,heading,body) VALUES(?,?,?,?)",
                               (mid, i, h, body))
                    return self._json({"ok": True, "id": mid, "title": clean_title(title, brand)[:120],
                                       "pages": 1, "sections": len(secs), "chars": len(text)})
                try:
                    r = _read_doc(name, data)
                except ValueError as e:
                    return self._err(str(e))
                first_line = next((l.strip() for l in (r.get("text") or "").splitlines() if l.strip()), "")
                title = str(b.get("title") or "").strip()[:120]
                stem = os.path.splitext(os.path.basename(name))[0][:120] if name else ""
                parsed = (r.get("title") or "").strip()
                # 品牌：用户没填就自己认（正文里出现厂商名，或文件名里有）
                brand = str(b.get("brand") or "").strip()[:40] or detect_brand(r.get("text"), name)
                if not title:
                    # PDF 里自带的标题经常只有品牌名（"E.Z.N.A.®"），那就用文件名
                    bad = (not parsed) or len(parsed) < 8 or parsed.endswith(("®", "™"))
                    if bad and len(stem) >= 3:
                        title = stem
                    elif parsed:
                        title = parsed
                    elif len(first_line) <= 60 and ("说明" in first_line or "试剂盒" in first_line):
                        title = first_line
                    else:
                        title = stem or "未命名说明书"
                title = clean_title(title, brand)[:120]
                ext = (name.rsplit(".", 1)[-1].lower() if "." in name else "")[:8]
                os.makedirs(DOCS_DIR, exist_ok=True)
                fname = ""
                if ext in ("pdf", "docx", "txt", "md", "markdown", "jpg", "jpeg", "png", "webp"):
                    if ext == "markdown":
                        ext = "md"
                    if ext == "jpeg":
                        ext = "jpg"
                    fname = uuid.uuid4().hex + "." + ext
                    with open(os.path.join(DOCS_DIR, fname), "wb") as f:
                        f.write(data)
                mid = insert(con,
                             "INSERT INTO manuals(title,brand,category,kind,ext,file,text,chars,"
                             "size,uploaded_by,scope_id) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                             (title, brand[:40], str(b.get("category") or "")[:16],
                              r.get("kind") or "text", ext, fname, r["text"], r.get("chars") or 0,
                              len(data), u["id"], current_scope(u)))
                for i, (h, body) in enumerate(split_sections(r["text"], drop_first=title)):
                    insert(con, "INSERT INTO manual_sections(manual_id,idx,heading,body) VALUES(?,?,?,?)",
                           (mid, i, h, body))
                return self._json({"ok": True, "id": mid, "title": title,
                                   "sections": one(con, "SELECT COUNT(*) c FROM manual_sections"
                                                       " WHERE manual_id=?", (mid,))["c"]})

            m = re.match(r"^/api/manuals/(\d+)/analyze$", p)
            if m:
                mid = int(m.group(1))
                sc, sa = scope_sql(u)
                man = one(con, f"SELECT * FROM manuals WHERE id=? AND {sc}", (mid,) + sa)
                if not man:
                    return self._err("说明书不存在", 404)
                if not ai_consent_ok(con, u):
                    return self._err("请先在设置里阅读并确认 AI 使用告知", 428)
                try:
                    pages = rows(con, "SELECT * FROM manual_pages WHERE manual_id=? ORDER BY idx", (mid,))
                    if pages:
                        # 拍照的说明书只做本机 OCR，不交给大模型：照片质量不可控，提炼容易失真
                        return self._err("拍照的说明书不做 AI 解析（照片质量不可控）。"
                                         "想要 AI 提炼，请上传 PDF / Word 原件。", 400)
                    out = manual_modules(man["text"], cfg=cfg_for(u["id"], con))
                except AIError as e:
                    return self._err("提炼失败：" + str(e), 502)
                run(con, "UPDATE manuals SET ai_json=?, ai_at=datetime('now','localtime') WHERE id=?",
                    (json.dumps(out, ensure_ascii=False), mid))
                # 顺手把空着的品牌补上
                if out.get("brand") and not man.get("brand"):
                    run(con, "UPDATE manuals SET brand=? WHERE id=?", (out["brand"], mid))
                    out["brand_filled"] = True
                out["at"] = one(con, "SELECT ai_at FROM manuals WHERE id=?", (mid,))["ai_at"]
                return self._json({"ok": True, "ai": out})

            m = re.match(r"^/api/manuals/(\d+)/translate$", p)
            if m:
                mid = int(m.group(1))
                sc, sa = scope_sql(u)
                man = one(con, f"SELECT * FROM manuals WHERE id=? AND {sc}", (mid,) + sa)
                if not man:
                    return self._err("说明书不存在", 404)
                if not ai_consent_ok(con, u):
                    return self._err("请先在设置里阅读并确认 AI 使用告知", 428)
                try:
                    txt = manual_translate(man["text"], cfg=cfg_for(u["id"], con))
                except AIError as e:
                    return self._err("翻译失败：" + str(e), 502)
                out = {"text": txt}
                run(con, "UPDATE manuals SET tr_json=?, tr_at=datetime('now','localtime') WHERE id=?",
                    (json.dumps(out, ensure_ascii=False), mid))
                out["at"] = one(con, "SELECT tr_at FROM manuals WHERE id=?", (mid,))["tr_at"]
                return self._json({"ok": True, "tr": out})

            if p == "/api/tags":
                name = str(b.get("name") or "").strip()[:40]
                if not name:
                    return self._err("标签名不能为空")
                sc, sa = personal_scope_sql(u)
                dup = one(con, f"SELECT * FROM tags WHERE lower(name)=lower(?) AND {sc}", (name,) + sa)
                if dup:
                    return self._json({"ok": True, "id": dup["id"], "existed": True,
                                       "tag": {"id": dup["id"], "name": dup["name"],
                                               "kind": dup["kind"], "color": dup["color"],
                                               "aliases": load_aliases(dup["aliases"])}})
                tid = insert(con,
                             "INSERT INTO tags(name,kind,color,aliases,scope_id) VALUES(?,?,?,?,?)",
                             (name, str(b.get("kind") or "other")[:16],
                              str(b.get("color") or "")[:16], dump_aliases(b.get("aliases")),
                              current_personal_scope(u)))
                return self._json({"ok": True, "id": tid, "existed": False,
                                   "tag": {"id": tid, "name": name,
                                           "kind": str(b.get("kind") or "other")[:16],
                                           "color": str(b.get("color") or "")[:16],
                                           "aliases": load_aliases(dump_aliases(b.get("aliases")))}})

            m = re.match(r"^/api/experiments/(\d+)/tags$", p)
            if m:
                eid = int(m.group(1))
                proj = project_of_experiment(con, eid)
                if not proj:
                    return self._err("实验不存在", 404)
                if not self._can_write(proj):
                    return
                ids = b.get("tag_ids") or []
                if not isinstance(ids, list):
                    ids = []
                clean = []
                for x in ids[:20]:
                    try:
                        clean.append(int(x))
                    except (TypeError, ValueError):
                        continue
                sc, sa = personal_scope_sql(u)
                run(con, "DELETE FROM experiment_tags WHERE experiment_id=?", (eid,))
                for tid in clean:
                    if one(con, f"SELECT id FROM tags WHERE id=? AND {sc}", (tid,) + sa):
                        run(con, "INSERT OR IGNORE INTO experiment_tags(experiment_id,tag_id) VALUES(?,?)",
                            (eid, tid))
                touch_project(con, proj["id"])
                return self._json({"ok": True, "tags": tags_of(con, eid, u)})

            m = re.match(r"^/api/templates/(\d+)/steps$", p)
            if m:
                tid = int(m.group(1))
                sc, sa = personal_scope_sql(u)
                t = one(con, f"SELECT * FROM templates WHERE id=? AND {sc}", (tid,) + sa)
                if not t:
                    return self._err("技能不存在", 404)
                steps = b.get("steps") or []
                clean = []
                for s in steps[:60]:
                    if not isinstance(s, dict):
                        continue
                    txt = str(s.get("text") or "").strip()[:300]
                    if not txt:
                        continue
                    pms = s.get("params") or {}
                    if not isinstance(pms, dict):
                        pms = {}
                    pms = {str(k)[:8]: str(v)[:24] for k, v in pms.items() if str(v).strip()}
                    clean.append((txt, dump_params(pms)))
                if not clean:
                    return self._err("技能至少要有一个步骤")
                run(con, "DELETE FROM template_steps WHERE template_id=?", (tid,))
                for i, (txt, pms) in enumerate(clean, 1):
                    insert(con, "INSERT INTO template_steps(template_id,seq,text,params) VALUES(?,?,?,?)",
                           (tid, i, txt, pms))
                return self._json({"ok": True, "steps": len(clean)})

            if p == "/api/templates":
                steps = b.get("steps") or []
                if not steps:
                    return self._err("模板至少要有一个步骤")
                tid = insert(con, "INSERT INTO templates(name,category,desc,uses,last_used,source,scope_id)"
                                  " VALUES(?,?,?,?,?,?,?)",
                             ((b.get("name") or "我的实验").strip(), b.get("category", ""),
                              b.get("desc") or f"由我的记录生成 · {len(steps)} 步", 0, "",
                              b.get("source", "upload"), current_personal_scope(u)))
                for i, s in enumerate(steps, 1):
                    insert(con, "INSERT INTO template_steps(template_id,seq,text,params) VALUES(?,?,?,?)",
                           (tid, i, s.get("text", ""), dump_params(s.get("params") or {})))
                return self._json({"ok": True, "id": tid, "steps": len(steps)})

            if p == "/api/goals":
                if not b.get("phase_id"):
                    return self._err("缺少 phase_id")
                proj = project_of_phase(con, b["phase_id"])
                if not self._can_write(proj):
                    return
                seq = one(con, "SELECT COALESCE(MAX(seq),0)+1 s FROM goals WHERE phase_id=?", (b["phase_id"],))["s"]
                gid = insert(con, "INSERT INTO goals(phase_id,name,seq) VALUES(?,?,?)",
                             (b["phase_id"], b.get("name", "新目标"), seq))
                touch_project(con, proj["id"])
                return self._json({"ok": True, "id": gid})

            if p == "/api/projects":
                return self._create_project(con, u, b)

            if p == "/api/phases":
                if not b.get("project_id"):
                    return self._err("缺少 project_id")
                proj = one(con, "SELECT * FROM projects WHERE id=?", (b["project_id"],))
                if not self._can_write(proj):
                    return
                seq = one(con, "SELECT COALESCE(MAX(seq),0)+1 s FROM phases WHERE project_id=?", (b["project_id"],))["s"]
                phid = insert(con, "INSERT INTO phases(project_id,name,seq,desc) VALUES(?,?,?,?)",
                              (b["project_id"], b.get("name", "新模块"), seq, b.get("desc", "")))
                touch_project(con, proj["id"])
                return self._json({"ok": True, "id": phid})

            if p == "/api/experiments/restore":
                phase_id = b.get("phase_id")
                proj = project_of_phase(con, phase_id) if phase_id else None
                if not proj or not self._can_write(proj):
                    return
                eid = insert(con,
                             "INSERT INTO experiments(phase_id,goal_id,name,status,planned_date,notes,"
                             "template_id,template_name,category,sort) VALUES(?,?,?,?,?,?,?,?,?,?)",
                             (phase_id, int(b.get("goal_id") or 0), b.get("name") or "恢复的实验",
                              b.get("status") or "planned", b.get("planned_date") or "",
                              b.get("notes") or "", int(b.get("template_id") or 0),
                              b.get("template_name") or "", b.get("category") or "其他",
                              int(b.get("sort") or 0)))
                for i, s in enumerate((b.get("steps") or [])[:120], 1):
                    insert(con, "INSERT INTO steps(experiment_id,seq,text,params,status,result) VALUES(?,?,?,?,?,?)",
                           (eid, i, s.get("text") or "", dump_params(s.get("params") or {}),
                            s.get("status") or "todo", s.get("result") or ""))
                touch_project(con, proj["id"])
                return self._json({"ok": True, "id": eid})

            if p == "/api/experiments/reorder":
                ids = b.get("ids") or []
                if not isinstance(ids, list) or not ids:
                    return self._err("缺少 ids")
                n = 0
                for i, eid in enumerate(ids[:300], 1):
                    try:
                        eid = int(eid)
                    except Exception:
                        continue
                    proj = project_of_experiment(con, eid)
                    if not proj or not self._can_write(proj):
                        continue
                    run(con, "UPDATE experiments SET sort=? WHERE id=?", (i, eid))
                    touch_project(con, proj["id"])
                    n += 1
                return self._json({"ok": True, "n": n})

            m = re.match(r"^/api/experiments/(\d+)/steps$", p)
            if m:
                eid = int(m.group(1))
                e = one(con, "SELECT * FROM experiments WHERE id=?", (eid,))
                if not e:
                    return self._err("实验不存在", 404)
                proj = project_of_experiment(con, eid)
                if not self._can_write(proj):
                    return
                clean = []
                for s in (b.get("steps") or [])[:80]:
                    if not isinstance(s, dict):
                        continue
                    txt = str(s.get("text") or "").strip()[:500]
                    if not txt:
                        continue
                    pms = s.get("params") or {}
                    if not isinstance(pms, dict):
                        pms = {}
                    pms = {str(k)[:8]: str(v)[:24] for k, v in pms.items() if str(v).strip()}
                    clean.append((txt, dump_params(pms)))
                if not clean:
                    return self._err("至少要有一个步骤")
                st = "done" if e["status"] == "done" else "todo"
                run(con, "DELETE FROM steps WHERE experiment_id=?", (eid,))
                for i, (txt, pms) in enumerate(clean, 1):
                    insert(con, "INSERT INTO steps(experiment_id,seq,text,params,status) VALUES(?,?,?,?,?)",
                           (eid, i, txt, pms, st))
                touch_project(con, proj["id"])
                return self._json({"ok": True, "steps": len(clean)})

            m = re.match(r"^/api/experiments/(\d+)/media$", p)
            if m:
                eid = int(m.group(1))
                e = one(con, "SELECT * FROM experiments WHERE id=?", (eid,))
                if not e:
                    return self._err("实验不存在", 404)
                proj = project_of_experiment(con, eid)
                if not self._can_write(proj):
                    return
                raw = b.get("data") or ""
                if not isinstance(raw, str) or not raw:
                    return self._err("没收到图片")
                try:
                    data = base64.b64decode(raw, validate=False)
                except (binascii.Error, ValueError):
                    return self._err("图片不完整（base64 解码失败），重拍一张")
                if not data:
                    return self._err("图片是空的")
                if len(data) > MEDIA_MAX_BYTES:
                    return self._err(f"图片太大了，上限 {MEDIA_MAX_BYTES // (1024 * 1024)} MB")
                ext = img_ext(data)
                if not ext:
                    return self._err("只支持 JPG / PNG / WebP")
                thumb = b""
                traw = b.get("thumb") or ""
                if isinstance(traw, str) and traw:
                    try:
                        thumb = base64.b64decode(traw, validate=False)
                    except (binascii.Error, ValueError):
                        thumb = b""
                if thumb and (len(thumb) > MEDIA_MAX_BYTES or not img_ext(thumb)):
                    thumb = b""
                os.makedirs(MEDIA_DIR, exist_ok=True)
                fname = uuid.uuid4().hex + "." + ext
                with open(os.path.join(MEDIA_DIR, fname), "wb") as f:
                    f.write(data)
                tname = ""
                if thumb:
                    tname = uuid.uuid4().hex + "_t." + img_ext(thumb)
                    with open(os.path.join(MEDIA_DIR, tname), "wb") as f:
                        f.write(thumb)
                mid = insert(con,
                             "INSERT INTO media(experiment_id,kind,file,thumb,w,h,bytes,caption)"
                             " VALUES(?,?,?,?,?,?,?,?)",
                             (eid, "photo", fname, tname,
                              int(b.get("w") or 0), int(b.get("h") or 0), len(data),
                              str(b.get("caption") or "")[:200]))
                touch_project(con, proj["id"])
                return self._json({"ok": True, "id": mid,
                                   "media": {"id": mid, "kind": "photo", "w": int(b.get("w") or 0),
                                             "h": int(b.get("h") or 0), "bytes": len(data),
                                             "caption": "", "created": ""}})

            if p == "/api/experiments":
                return self._create_experiment(con, u, b)

            if p == "/api/steps":
                eid = b.get("experiment_id")
                if not eid:
                    return self._err("缺少 experiment_id")
                proj = project_of_experiment(con, eid)
                if not self._can_write(proj):
                    return
                seq = one(con, "SELECT COALESCE(MAX(seq),0)+1 s FROM steps WHERE experiment_id=?", (eid,))["s"]
                sid = insert(con, "INSERT INTO steps(experiment_id,seq,text,params) VALUES(?,?,?,?)",
                             (eid, seq, b.get("text", "新步骤"), dump_params(b.get("params") or {})))
                touch_project(con, proj["id"])
                return self._json({"ok": True, "id": sid})

            m = re.match(r"^/api/experiments/(\d+)/promote$", p)
            if m:
                return self._promote(con, u, int(m.group(1)), b)

            if p == "/api/assign":
                if u["role"] != "pi":
                    return self._err("只有导师可以下发课题", 403)
                return self._assign(con, u, b)

            if p == "/api/invites":
                if u["role"] != "pi":
                    return self._err("只有导师可以生成邀请", 403)
                return self._make_invite(con, u)

            if p == "/api/reset":
                if u["role"] != "pi":
                    return self._err("只有导师可以重置演示数据", 403)
                wipe_data(con)
                seed(con)
                adopt_legacy(con, u["id"])
                return self._json({"ok": True})

            if p.startswith("/api/"):
                # 常见原因：改了 app.py 但服务没重启，前端调的新接口在旧进程里不存在
                return self._err("没有这个接口：%s。改过代码的话，重启一次 python app.py" % p, 404)
            return self._err("not found", 404)
        finally:
            try:
                con.close()
            except Exception:
                pass

    def _create_experiment(self, con, u, b):
        phase_id = b.get("phase_id")
        if not phase_id:
            return self._err("缺少 phase_id")
        proj = project_of_phase(con, phase_id)
        if not self._can_write(proj):
            return
        goal_id = int(b.get("goal_id") or 0)
        if goal_id and not one(con, "SELECT id FROM goals WHERE id=? AND phase_id=?", (goal_id, phase_id)):
            goal_id = 0
        if not goal_id:
            g = one(con, "SELECT id FROM goals WHERE phase_id=? AND status='running' ORDER BY seq LIMIT 1", (phase_id,)) \
                or one(con, "SELECT id FROM goals WHERE phase_id=? ORDER BY seq LIMIT 1", (phase_id,))
            goal_id = g["id"] if g else 0
        tpl_id = int(b.get("template_id") or 0)
        sc, sa = personal_scope_sql(u)
        tpl = one(con, f"SELECT * FROM templates WHERE id=? AND {sc}", (tpl_id,) + sa) if tpl_id else None
        tsteps = rows(con, "SELECT * FROM template_steps WHERE template_id=? ORDER BY seq,id", (tpl_id,)) if tpl else []
        name = (b.get("name") or "").strip() or (tpl["name"] if tpl else "新实验")
        planned = b.get("planned_date") or date.today().isoformat()
        eid = insert(con,
                     "INSERT INTO experiments(phase_id,goal_id,name,status,planned_date,notes,"
                     "template_id,template_name,category) VALUES(?,?,?,?,?,?,?,?,?)",
                     (phase_id, goal_id, name, "planned", planned, b.get("notes", ""),
                      tpl_id, tpl["name"] if tpl else "", b.get("category") or (tpl["name"] if tpl else "其他")))
        for i, s in enumerate(tsteps, 1):
            insert(con, "INSERT INTO steps(experiment_id,seq,text,params) VALUES(?,?,?,?)",
                   (eid, i, s["text"], s["params"]))
        if tpl:
            run(con, "UPDATE templates SET uses=uses+1, last_used=? WHERE id=?", (planned, tpl_id))
        touch_project(con, proj["id"])
        return self._json({"ok": True, "id": eid, "steps": len(tsteps)})

    def _promote(self, con, u, eid, b):
        e = one(con, "SELECT * FROM experiments WHERE id=?", (eid,))
        if not e:
            return self._err("实验不存在", 404)
        proj = project_of_experiment(con, eid)
        if not self._can_write(proj):
            return
        steps = rows(con, "SELECT * FROM steps WHERE experiment_id=? ORDER BY seq,id", (eid,))
        if not steps:
            return self._err("该实验没有步骤")
        name = (b.get("name") or "").strip() or e["name"]
        tid = insert(con, "INSERT INTO templates(name,category,desc,uses,last_used,source,scope_id)"
                          " VALUES(?,?,?,?,?,?,?)",
                     (name, b.get("category", "我的沉淀"),
                      f"由「{e['name']}」沉淀 · {len(steps)} 步", 1, date.today().isoformat(), "promote",
                      current_personal_scope(u)))
        for i, s in enumerate(steps, 1):
            insert(con, "INSERT INTO template_steps(template_id,seq,text,params) VALUES(?,?,?,?)",
                   (tid, i, s["text"], s["params"]))
        return self._json({"ok": True, "id": tid, "name": name})

    def do_PATCH(self):
        p = urlparse(self.path).path
        if not self._csrf_ok():
            return self._err("请求来源不对，刷新页面再试", 403)
        try:
            b = self._body()
        except BodyTooLarge:
            return self._err("请求体太大了", 413)
        u, stop = self._auth(p)
        if stop:
            return
        con = db()
        try:
            m = re.match(r"^/api/members/(\d+)$", p)
            if m:
                if u["role"] != "pi":
                    return self._err("只有导师可以管理成员", 403)
                return self._member_update(con, int(m.group(1)), b)

            m = re.match(r"^/api/templates/(\d+)$", p)
            if m:
                tid = int(m.group(1))
                sc, sa = personal_scope_sql(u)
                t = one(con, f"SELECT * FROM templates WHERE id=? AND {sc}", (tid,) + sa)
                if not t:
                    return self._err("技能不存在", 404)
                fields, args = [], []
                if "name" in b:
                    nm = str(b["name"]).strip()[:60]
                    if not nm:
                        return self._err("技能名不能为空")
                    fields.append("name=?")
                    args.append(nm)
                if "category" in b:
                    fields.append("category=?")
                    args.append(str(b["category"]).strip()[:20])
                if "desc" in b:
                    fields.append("desc=?")
                    args.append(str(b["desc"]).strip()[:200])
                if not fields:
                    return self._err("没有要改的字段")
                args.append(tid)
                run(con, f"UPDATE templates SET {','.join(fields)} WHERE id=?", args)
                return self._json({"ok": True})

            m = re.match(r"^/api/experiments/(\d+)$", p)
            if m:
                eid = int(m.group(1))
                e = one(con, "SELECT * FROM experiments WHERE id=?", (eid,))
                if not e:
                    return self._err("实验不存在", 404)
                proj = project_of_experiment(con, eid)
                if not self._can_write(proj):
                    return
                fields, args = [], []
                if "name" in b:
                    nm = str(b["name"]).strip()[:80]
                    if not nm:
                        return self._err("实验名不能为空")
                    fields.append("name=?")
                    args.append(nm)
                if "category" in b:
                    fields.append("category=?")
                    args.append(str(b["category"]).strip()[:20])
                if "planned_date" in b:
                    fields.append("planned_date=?")
                    args.append(str(b["planned_date"]).strip()[:10])
                if "notes" in b:
                    fields.append("notes=?")
                    args.append(str(b["notes"])[:2000])
                if "status" in b:
                    st = str(b["status"]).strip()
                    if st not in ("planned", "running", "done", "failed"):
                        return self._err("状态只能是 planned / running / done / failed")
                    fields.append("status=?")
                    args.append(st)
                    # 步骤勾选已经取消，完成状态由这一个开关决定；同步步骤状态，
                    # 保证今日卡片/日程里的 x/y 步、进度条仍然一致
                    run(con, "UPDATE steps SET status=? WHERE experiment_id=?",
                        ("done" if st == "done" else "todo", eid))
                if not fields:
                    return self._err("没有要改的字段")
                args.append(eid)
                run(con, f"UPDATE experiments SET {','.join(fields)} WHERE id=?", args)
                touch_project(con, proj["id"])
                return self._json({"ok": True})

            m = re.match(r"^/api/steps/(\d+)$", p)
            if m:
                sid = int(m.group(1))
                s = one(con, "SELECT * FROM steps WHERE id=?", (sid,))
                if not s:
                    return self._err("步骤不存在", 404)
                proj = project_of_experiment(con, s["experiment_id"])
                if not self._can_write(proj):
                    return
                fields, args = [], []
                for k in ("text", "result", "status"):
                    if k in b:
                        fields.append(f"{k}=?")
                        args.append(b[k])
                if "params" in b:
                    fields.append("params=?")
                    args.append(dump_params(b["params"]))
                if fields:
                    args.append(sid)
                    run(con, f"UPDATE steps SET {','.join(fields)} WHERE id=?", args)
                    touch_project(con, proj["id"])
                return self._json({"ok": True})

            m = re.match(r"^/api/goals/(\d+)$", p)
            if m:
                gid = int(m.group(1))
                g = one(con, "SELECT * FROM goals WHERE id=?", (gid,))
                if not g:
                    return self._err("目标不存在", 404)
                proj = project_of_goal(con, gid)
                if not self._can_write(proj):
                    return
                fields, args = [], []
                if "name" in b:
                    fields.append("name=?")
                    args.append(b["name"])
                if "note" in b:
                    fields.append("note=?")
                    args.append(b["note"])
                if "status" in b:
                    st = b["status"]
                    fields.append("status=?")
                    args.append(st)
                    fields.append("done_date=?")
                    args.append(date.today().isoformat() if st == "done" else "")
                if fields:
                    args.append(gid)
                    run(con, f"UPDATE goals SET {','.join(fields)} WHERE id=?", args)
                    touch_project(con, proj["id"])
                return self._json({"ok": True})

            m = re.match(r"^/api/manuals/(\d+)$", p)
            if m:
                mid = int(m.group(1))
                sc, sa = scope_sql(u)
                man = one(con, f"SELECT * FROM manuals WHERE id=? AND {sc}", (mid,) + sa)
                if not man:
                    return self._err("说明书不存在", 404)
                if man["uploaded_by"] and man["uploaded_by"] != u["id"] and u["role"] != "pi":
                    return self._err("只有上传的人或导师能改", 403)
                fields, args = [], []
                if "title" in b:
                    t = str(b["title"]).strip()[:120]
                    if not t:
                        return self._err("标题不能空")
                    fields.append("title=?")
                    args.append(t)
                if "brand" in b:
                    fields.append("brand=?")
                    args.append(str(b["brand"]).strip()[:40])
                if not fields:
                    return self._err("没有要改的字段")
                args.append(mid)
                run(con, f"UPDATE manuals SET {','.join(fields)} WHERE id=?", args)
                return self._json({"ok": True})

            m = re.match(r"^/api/tags/(\d+)$", p)
            if m:
                tid = int(m.group(1))
                sc, sa = personal_scope_sql(u)
                t = one(con, f"SELECT * FROM tags WHERE id=? AND {sc}", (tid,) + sa)
                if not t:
                    return self._err("标签不存在", 404)
                fields, args = [], []
                if "name" in b:
                    nm = str(b["name"]).strip()[:40]
                    if not nm:
                        return self._err("标签名不能为空")
                    dup = one(con, f"SELECT id FROM tags WHERE lower(name)=lower(?) AND id<>? AND {sc}",
                              (nm, tid) + sa)
                    if dup:
                        return self._err("已经有一个同名标签了")
                    fields.append("name=?")
                    args.append(nm)
                if "kind" in b:
                    fields.append("kind=?")
                    args.append(str(b["kind"])[:16])
                if "color" in b:
                    fields.append("color=?")
                    args.append(str(b["color"])[:16])
                if "aliases" in b:
                    fields.append("aliases=?")
                    args.append(dump_aliases(b["aliases"]))
                if not fields:
                    return self._err("没有要改的字段")
                args.append(tid)
                run(con, f"UPDATE tags SET {','.join(fields)} WHERE id=?", args)
                return self._json({"ok": True})

            m = re.match(r"^/api/projects/(\d+)$", p)
            if m:
                pid = int(m.group(1))
                proj = one(con, "SELECT * FROM projects WHERE id=?", (pid,))
                if not self._can_write(proj):
                    return
                fields, args = [], []
                for k in ("name", "code", "desc"):
                    if k in b:
                        fields.append(f"{k}=?")
                        args.append(b[k])
                if fields:
                    args.append(pid)
                    run(con, f"UPDATE projects SET {','.join(fields)} WHERE id=?", args)
                    touch_project(con, pid)
                return self._json({"ok": True})

            m = re.match(r"^/api/phases/(\d+)$", p)
            if m:
                phid = int(m.group(1))
                proj = project_of_phase(con, phid)
                if not self._can_write(proj):
                    return
                fields, args = [], []
                for k in ("name", "desc"):
                    if k in b:
                        fields.append(f"{k}=?")
                        args.append(b[k])
                if "seq" in b:
                    fields.append("seq=?")
                    args.append(int(b["seq"] or 0))
                if fields:
                    args.append(phid)
                    run(con, f"UPDATE phases SET {','.join(fields)} WHERE id=?", args)
                    touch_project(con, proj["id"])
                return self._json({"ok": True})

            m = re.match(r"^/api/experiments/(\d+)$", p)
            if m:
                eid = int(m.group(1))
                proj = project_of_experiment(con, eid)
                if not proj:
                    return self._err("实验不存在", 404)
                if not self._can_write(proj):
                    return
                fields, args = [], []
                for k in ("name", "status", "planned_date", "notes", "category"):
                    if k in b:
                        fields.append(f"{k}=?")
                        args.append(b[k])
                if "goal_id" in b:
                    fields.append("goal_id=?")
                    args.append(int(b["goal_id"] or 0))
                if fields:
                    args.append(eid)
                    run(con, f"UPDATE experiments SET {','.join(fields)} WHERE id=?", args)
                    touch_project(con, proj["id"])
                return self._json({"ok": True})

            return self._err("not found", 404)
        finally:
            try:
                con.close()
            except Exception:
                pass

    def do_DELETE(self):
        p = urlparse(self.path).path
        if not self._csrf_ok():
            return self._err("请求来源不对，刷新页面再试", 403)
        u, stop = self._auth(p)
        if stop:
            return
        con = db()
        try:
            m = re.match(r"^/api/manuals/(\d+)/page/(\d+)$", p)
            if m:
                mid, idx = int(m.group(1)), int(m.group(2))
                sc, sa = scope_sql(u)
                man = one(con, f"SELECT * FROM manuals WHERE id=? AND {sc}", (mid,) + sa)
                if not man:
                    return self._err("说明书不存在", 404)
                if man["uploaded_by"] and man["uploaded_by"] != u["id"] and u["role"] != "pi":
                    return self._err("只有上传的人或导师能删", 403)
                pg = one(con, "SELECT * FROM manual_pages WHERE manual_id=? AND idx=?", (mid, idx))
                if not pg:
                    return self._err("这一页不存在", 404)
                fp = os.path.join(DOCS_DIR, os.path.basename(pg["file"]))
                try:
                    if os.path.isfile(fp):
                        os.remove(fp)
                except OSError:
                    pass
                run(con, "DELETE FROM manual_pages WHERE manual_id=? AND idx=?", (mid, idx))
                # 后面的页整体前移，保证 idx 连续（页码从 1 开始，和上传时一致）
                rest = rows(con, "SELECT idx FROM manual_pages WHERE manual_id=? ORDER BY idx", (mid,))
                for newidx, r in enumerate(rest, 1):
                    if r["idx"] != newidx:
                        run(con, "UPDATE manual_pages SET idx=? WHERE manual_id=? AND idx=?",
                            (newidx, mid, r["idx"]))
                left = len(rest)
                if left == 0:
                    # 最后一张也删了 → 这份拍照说明书没有内容了，整份删掉
                    delete_manual(con, mid)
                return self._json({"ok": True, "doc_deleted": left == 0, "pages": left})

            m = re.match(r"^/api/manuals/(\d+)$", p)
            if m:
                mid = int(m.group(1))
                sc, sa = scope_sql(u)
                man = one(con, f"SELECT * FROM manuals WHERE id=? AND {sc}", (mid,) + sa)
                if not man:
                    return self._err("说明书不存在", 404)
                if man["uploaded_by"] and man["uploaded_by"] != u["id"] and u["role"] != "pi":
                    return self._err("只有上传的人或导师能删这本说明书", 403)
                delete_manual(con, mid)
                return self._json({"ok": True})

            m = re.match(r"^/api/tags/(\d+)$", p)
            if m:
                tid = int(m.group(1))
                sc, sa = personal_scope_sql(u)
                t = one(con, f"SELECT * FROM tags WHERE id=? AND {sc}", (tid,) + sa)
                if not t:
                    return self._err("标签不存在", 404)
                delete_tag(con, tid)
                return self._json({"ok": True})

            m = re.match(r"^/api/media/(\d+)$", p)
            if m:
                mid = int(m.group(1))
                row = one(con, "SELECT * FROM media WHERE id=?", (mid,))
                if not row:
                    return self._err("图片不存在", 404)
                proj = project_of_experiment(con, row["experiment_id"])
                if not self._can_write(proj):
                    return
                for name in (row["file"], row["thumb"]):
                    if not name:
                        continue
                    fp = os.path.join(MEDIA_DIR, os.path.basename(name))
                    try:
                        if os.path.isfile(fp):
                            os.remove(fp)
                    except OSError:
                        pass
                run(con, "DELETE FROM media WHERE id=?", (mid,))
                touch_project(con, proj["id"])
                return self._json({"ok": True})

            m = re.match(r"^/api/projects/(\d+)$", p)
            if m:
                proj = one(con, "SELECT * FROM projects WHERE id=?", (int(m.group(1)),))
                if not self._can_write(proj):
                    return
                delete_project(con, proj["id"])
                return self._json({"ok": True})
            m = re.match(r"^/api/phases/(\d+)$", p)
            if m:
                phid = int(m.group(1))
                proj = project_of_phase(con, phid)
                if not self._can_write(proj):
                    return
                delete_phase(con, phid)
                touch_project(con, proj["id"])
                return self._json({"ok": True})
            m = re.match(r"^/api/experiments/(\d+)$", p)
            if m:
                eid = int(m.group(1))
                proj = project_of_experiment(con, eid)
                if not proj:
                    return self._err("实验不存在", 404)
                if not self._can_write(proj):
                    return
                delete_experiment_data(con, eid)
                touch_project(con, proj["id"])
                return self._json({"ok": True})
            m = re.match(r"^/api/steps/(\d+)$", p)
            if m:
                sid = int(m.group(1))
                proj = project_of_step(con, sid)
                if not proj:
                    return self._err("步骤不存在", 404)
                if not self._can_write(proj):
                    return
                run(con, "DELETE FROM steps WHERE id=?", (sid,))
                touch_project(con, proj["id"])
                return self._json({"ok": True})
            m = re.match(r"^/api/goals/(\d+)$", p)
            if m:
                gid = int(m.group(1))
                proj = project_of_goal(con, gid)
                if not proj:
                    return self._err("目标不存在", 404)
                if not self._can_write(proj):
                    return
                run(con, "UPDATE experiments SET goal_id=0 WHERE goal_id=?", (gid,))
                run(con, "DELETE FROM goals WHERE id=?", (gid,))
                touch_project(con, proj["id"])
                return self._json({"ok": True})
            m = re.match(r"^/api/templates/(\d+)$", p)
            if m:
                tid = int(m.group(1))
                sc, sa = personal_scope_sql(u)
                if not one(con, f"SELECT id FROM templates WHERE id=? AND {sc}", (tid,) + sa):
                    return self._err("技能不存在", 404)
                delete_template(con, tid)
                return self._json({"ok": True})
            return self._err("not found", 404)
        finally:
            try:
                con.close()
            except Exception:
                pass

def _remove_media_file(directory, name):
    if not name:
        return
    fp = os.path.join(directory, os.path.basename(name))
    try:
        if os.path.isfile(fp):
            os.remove(fp)
    except OSError:
        pass


def delete_manual(con, mid):
    man = one(con, "SELECT file FROM manuals WHERE id=?", (mid,))
    if not man:
        return
    _remove_media_file(DOCS_DIR, man["file"])
    for pg in rows(con, "SELECT file FROM manual_pages WHERE manual_id=?", (mid,)):
        _remove_media_file(DOCS_DIR, pg["file"])
    run(con, "DELETE FROM manual_pages WHERE manual_id=?", (mid,))
    run(con, "DELETE FROM manual_sections WHERE manual_id=?", (mid,))
    run(con, "DELETE FROM manuals WHERE id=?", (mid,))


def delete_template(con, tid):
    run(con, "DELETE FROM template_steps WHERE template_id=?", (tid,))
    run(con, "DELETE FROM templates WHERE id=?", (tid,))


def delete_tag(con, tid):
    run(con, "DELETE FROM experiment_tags WHERE tag_id=?", (tid,))
    run(con, "DELETE FROM tags WHERE id=?", (tid,))


def delete_experiment_data(con, eid):
    """删实验时把照片文件、照片行、标签关联、步骤一并清掉。"""
    for r in rows(con, "SELECT file,thumb FROM media WHERE experiment_id=?", (eid,)):
        _remove_media_file(MEDIA_DIR, r["file"])
        _remove_media_file(MEDIA_DIR, r["thumb"])
    run(con, "DELETE FROM media WHERE experiment_id=?", (eid,))
    run(con, "DELETE FROM experiment_tags WHERE experiment_id=?", (eid,))
    run(con, "DELETE FROM steps WHERE experiment_id=?", (eid,))
    run(con, "DELETE FROM experiments WHERE id=?", (eid,))


def delete_phase(con, phase_id):
    for e in rows(con, "SELECT id FROM experiments WHERE phase_id=?", (phase_id,)):
        delete_experiment_data(con, e["id"])
    run(con, "DELETE FROM goals WHERE phase_id=?", (phase_id,))
    run(con, "DELETE FROM phases WHERE id=?", (phase_id,))


def delete_project(con, project_id):
    for ph in rows(con, "SELECT id FROM phases WHERE project_id=?", (project_id,)):
        delete_phase(con, ph["id"])
    run(con, "DELETE FROM projects WHERE id=?", (project_id,))


def delete_account(con, u):
    """注销学生账号：删自己的课题（含照片）、个人资料；组内说明书去标识化。"""
    uid = int(u["id"])
    if u["role"] == "pi":
        return "导师账号不能在这里注销。"
    for p in rows(con, "SELECT id FROM projects WHERE owner_id=?", (uid,)):
        delete_project(con, p["id"])
    for m in rows(con, "SELECT id,scope_id FROM manuals WHERE uploaded_by=?", (uid,)):
        if int(m["scope_id"] or 0) == -uid:
            delete_manual(con, m["id"])
        else:
            # 课题组共享资料保留，但不再关联到注销的人
            run(con, "UPDATE manuals SET uploaded_by=0 WHERE id=?", (m["id"],))
    for t in rows(con, "SELECT id FROM templates WHERE scope_id=?", (-uid,)):
        delete_template(con, t["id"])
    for t in rows(con, "SELECT id FROM tags WHERE scope_id=?", (-uid,)):
        delete_tag(con, t["id"])
    run(con, "UPDATE invites SET used_by=0 WHERE used_by=?", (uid,))
    run(con, "DELETE FROM sessions WHERE user_id=?", (uid,))
    run(con, "DELETE FROM user_ai WHERE user_id=?", (uid,))
    run(con, "DELETE FROM email_codes WHERE email=?", (normalize_email(u["email"] or u["username"]),))
    run(con, "DELETE FROM account_codes WHERE user_id=?", (uid,))
    run(con, "DELETE FROM auth_log WHERE who IN (?,?)", (u["username"], u["email"] or u["username"]))
    run(con, "DELETE FROM users WHERE id=?", (uid,))
    return ""

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--host", default="0.0.0.0")
    ap.add_argument("--reset", action="store_true", help="清空并重新灌入演示数据（保留账号）")
    ap.add_argument("--demo", action="store_true", help="灌入多角色演示数据（1 导师 + 2 学生 + 3 课题）")
    ap.add_argument("--reset-password", metavar="LOGIN", default="",
                    help="按登录名或邮箱重设密码（服务器管理员）")
    ap.add_argument("--create-pi", action="store_true",
                    help="已有学生但没有导师时，创建一位导师账号")
    ap.add_argument("--create-account", action="store_true",
                    help="离线/本机模式：手动创建一个学生账号")
    ap.add_argument("--open", action="store_true", help="启动后自动打开浏览器")
    a = ap.parse_args()

    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

    if a.reset_password:
        init_schema()
        sys.exit(cli_reset_password(a.reset_password))
    if a.create_pi:
        init_schema()
        sys.exit(cli_create_pi())
    if a.create_account:
        init_schema()
        sys.exit(cli_create_account())

    ensure_db(reset=a.reset, demo=a.demo)
    srv = ThreadingHTTPServer((a.host, a.port), Handler)
    ip = lan_ip()
    if a.open:
        import threading as _th, webbrowser as _wb
        _th.Timer(1.2, lambda: _wb.open("http://127.0.0.1:%d" % a.port)).start()
    print("\n  LabNote  v%s · 课题组版" % APP_VERSION)
    print("  " + "-" * 46)
    print(f"  本机：  http://127.0.0.1:{a.port}")
    print(f"  手机：  http://{ip}:{a.port}   （同一 WiFi）")
    print(f"  数据：  {DB_PATH}")
    if a.demo:
        print("  演示：  demo-pi / labnote（导师）· demo-stu1 / demo-stu2 / demo-stu3 / labnote（学生）")
    print("  " + "-" * 46)
    print("  Ctrl+C 停止\n")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("  已停止")

if __name__ == "__main__":
    main()
