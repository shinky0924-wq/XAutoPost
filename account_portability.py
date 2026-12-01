#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
アカウント丸ごと移行（書き出し/取り込み .zip）＆ ポータブルセッション管理モジュール
- Windows Chrome DPAPI 暗号化による別PC・VPS移行時のログアウト対策
- portable_session.json (Cookie + localStorage) の安全保存・保護・自動再バインド
- Zip Slip 対策済み .zip エクスポート / プレビュー付きインポート
"""

from __future__ import annotations

import glob
import json
import os
import platform
import re
import shutil
import socket
import stat
import unicodedata
import zipfile
from datetime import datetime

try:
    import openpyxl
    HAS_OPENPYXL = True
except Exception:
    openpyxl = None
    HAS_OPENPYXL = False


PORTABLE_SESSION_FILENAME = "portable_session.json"
FINGERPRINT_FILENAME = "fingerprint.json"
REBIND_FLAG_FILENAME = ".portable_needs_rebind"
MANIFEST_FILENAME = "account_manifest.json"
MANIFEST_FORMAT_VERSION = 1

TARGET_COOKIE_DOMAINS = ("x.com", "twitter.com", "twimg.com")
TARGET_ORIGIN_DOMAINS = ("x.com", "twitter.com")

PROFILE_LOCK_FILENAMES = {
    "SingletonLock",
    "SingletonCookie",
    "SingletonSocket",
    "lockfile",
}

PROFILE_CACHE_DIR_NAMES = {
    "cache",
    "code cache",
    "gpucache",
    "grshadercache",
    "dawncache",
    "dawngraphitecache",
    "dawnwebgpucache",
    "shadercache",
    "crashpad",
    "media cache",
    "cachestorage",
    "scriptcache",
    "blob storage",
    "browsermetrics",
    "optimizationguidepredictionmodels",
    "safe browsing",
    "component_crx_cache",
    "extensions_crx_cache",
    "ondeviceheadsuggestmodel",
    "hyphen-data",
    "subresource filter",
}

PROFILE_TRANSIENT_SUFFIXES = (".tmp", "-wal", "-shm", ".old")

STALE_COOKIE_BASENAMES = {
    "cookies",
    "cookies-journal",
    "cookies-wal",
    "cookies-shm",
}

# 未ログイン・認証画面・電話番号/SMS確認・凍結時の上書き防止キーワード
UNSAFE_SESSION_URL_TOKENS = (
    "/i/flow/login",
    "/login",
    "/account/access",
    "/account/login_challenge",
    "/challenge",
    "/verify",
    "/suspended",
    "/i/flow/consent",
)

UNSAFE_SESSION_TEXT_TOKENS = (
    "電話番号",
    "sms",
    "確認コード",
    "認証コード",
    "本人確認",
    "アカウントが凍結",
    "アカウントは凍結",
    "アカウントがロック",
    "一時的に制限",
    "不審なログイン",
    "verify your identity",
    "enter your phone",
    "verification code",
    "check your email",
    "suspicious login",
    "your account has been suspended",
    "your account is locked",
    "sign in to x",
    "xにログイン",
)


def normalize_id(raw: str) -> str:
    return str(raw or "").strip().lstrip("@").strip().lower()


def sanitize_profile_name(raw: str) -> str:
    cleaned = str(raw or "").strip().lstrip("@").strip()
    cleaned = re.sub(r'[<>:"/\\|?*]', "_", cleaned)
    return cleaned or "unknown"


def get_sessions_root(app_dir: str) -> str:
    bs = os.path.join(app_dir, "browser_sessions")
    cp = os.path.join(app_dir, "chrome_profiles")
    if os.path.isdir(bs) or not os.path.isdir(cp):
        return bs
    return cp


def resolve_profile_dir_existing(app_dir: str, clean_id: str) -> tuple[str | None, str]:
    """既存のプロファイルフォルダがあれば (abs_path, dir_name) を返す。無ければ (None, clean_id)。"""
    safe_id = sanitize_profile_name(clean_id)
    roots = [
        os.path.join(app_dir, "browser_sessions"),
        os.path.join(app_dir, "chrome_profiles"),
    ]
    for root in roots:
        if not os.path.isdir(root):
            continue
        for cand in (safe_id, f"_{safe_id}"):
            full = os.path.join(root, cand)
            if os.path.isdir(full):
                return os.path.abspath(full), cand
        # 大文字小文字違いの検索
        low_targets = {safe_id.lower(), f"_{safe_id.lower()}"}
        try:
            for entry in os.listdir(root):
                if entry.lower() in low_targets:
                    full = os.path.join(root, entry)
                    if os.path.isdir(full):
                        return os.path.abspath(full), entry
        except OSError:
            pass
    return None, safe_id


def get_host_fingerprint() -> dict:
    return {
        "hostname": socket.gethostname(),
        "platform": platform.system(),
        "machine": platform.machine(),
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def read_host_fingerprint(profile_dir: str) -> dict | None:
    p = os.path.join(profile_dir, FINGERPRINT_FILENAME)
    if not os.path.isfile(p):
        return None
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def write_host_fingerprint(profile_dir: str) -> None:
    os.makedirs(profile_dir, exist_ok=True)
    p = os.path.join(profile_dir, FINGERPRINT_FILENAME)
    tmp = f"{p}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(get_host_fingerprint(), f, ensure_ascii=False, indent=2)
    os.replace(tmp, p)


def has_portable_session(profile_dir: str) -> bool:
    p = os.path.join(profile_dir, PORTABLE_SESSION_FILENAME)
    return os.path.isfile(p) and os.path.getsize(p) > 2


def read_portable_session(profile_dir: str) -> dict | None:
    p = os.path.join(profile_dir, PORTABLE_SESSION_FILENAME)
    if not os.path.isfile(p):
        return None
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def _is_stale_cookie_relpath(rel_posix: str) -> bool:
    parts = [p.lower() for p in rel_posix.strip("/").split("/") if p]
    if not parts:
        return False
    base = parts[-1]
    if base in STALE_COOKIE_BASENAMES:
        # Default/Cookies, Default/Network/Cookies, Profile 1/Cookies, Profile 1/Network/Cookies, etc.
        return True
    return False


def _is_lock_relpath(rel_posix: str) -> bool:
    parts = [p for p in rel_posix.strip("/").split("/") if p]
    return bool(parts and parts[-1] in PROFILE_LOCK_FILENAMES)


def _should_skip_profile_file_on_export(rel_posix: str) -> bool:
    parts = [p for p in rel_posix.strip("/").split("/") if p]
    if not parts:
        return True
    for seg in parts[:-1]:
        if seg.lower() in PROFILE_CACHE_DIR_NAMES:
            return True
    fname = parts[-1]
    fname_low = fname.lower()
    if fname in PROFILE_LOCK_FILENAMES or fname == REBIND_FLAG_FILENAME:
        return True
    if fname_low in PROFILE_CACHE_DIR_NAMES:
        return True
    if any(fname_low.endswith(suf) for suf in PROFILE_TRANSIENT_SUFFIXES):
        return True
    return False


def remove_stale_cookies_and_locks(profile_dir: str) -> list[str]:
    """古いDPAPI暗号化Cookiesファイル群およびロックファイルを削除する"""
    removed: list[str] = []
    if not os.path.isdir(profile_dir):
        return removed

    for lock_name in PROFILE_LOCK_FILENAMES:
        lp = os.path.join(profile_dir, lock_name)
        if os.path.exists(lp) or os.path.islink(lp):
            try:
                os.remove(lp)
                removed.append(lock_name)
            except Exception:
                pass

    # Default や Profile * 内の Cookies* / Network/Cookies* を除去
    try:
        entries = os.listdir(profile_dir)
    except OSError:
        entries = []

    sub_candidates = []
    for entry in entries:
        low = entry.lower()
        if low == "default" or low.startswith("profile "):
            sub_candidates.append(os.path.join(profile_dir, entry))

    for sub in sub_candidates:
        if not os.path.isdir(sub):
            continue
        for base_dir in (sub, os.path.join(sub, "Network")):
            if not os.path.isdir(base_dir):
                continue
            for cname in ("Cookies", "Cookies-journal", "Cookies-wal", "Cookies-shm"):
                cp = os.path.join(base_dir, cname)
                if os.path.exists(cp):
                    try:
                        os.remove(cp)
                        removed.append(os.path.relpath(cp, profile_dir).replace("\\", "/"))
                    except Exception:
                        pass
    return removed


def mark_needs_rebind(profile_dir: str, reason: str = "imported") -> None:
    os.makedirs(profile_dir, exist_ok=True)
    flag_path = os.path.join(profile_dir, REBIND_FLAG_FILENAME)
    payload = {
        "reason": reason,
        "marked_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "target_host": socket.gethostname(),
    }
    with open(flag_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def clear_rebind_flag(profile_dir: str) -> None:
    flag_path = os.path.join(profile_dir, REBIND_FLAG_FILENAME)
    if os.path.exists(flag_path):
        try:
            os.remove(flag_path)
        except Exception:
            pass


def should_rebind_profile(profile_dir: str) -> tuple[bool, str]:
    if not os.path.isdir(profile_dir):
        return False, ""
    flag_path = os.path.join(profile_dir, REBIND_FLAG_FILENAME)
    if os.path.exists(flag_path):
        return True, "rebind_flag"

    if not has_portable_session(profile_dir):
        return False, ""

    fp = read_host_fingerprint(profile_dir)
    if fp:
        cur_host = socket.gethostname()
        cur_plat = platform.system()
        old_host = str(fp.get("hostname") or "").strip()
        old_plat = str(fp.get("platform") or "").strip()
        if old_host and old_host != cur_host:
            return True, f"host_changed({old_host}->{cur_host})"
        if old_plat and old_plat != cur_plat:
            return True, f"platform_changed({old_plat}->{cur_plat})"
    return False, ""


def prepare_profile_before_launch(profile_dir: str, logger=None) -> bool:
    """
    ブラウザ起動直前に呼び出し、環境変化または取り込みフラグがある場合は
    古いDPAPI Cookiesとロックファイルを除去して再バインド準備を行う。
    """
    need, reason = should_rebind_profile(profile_dir)
    if not need:
        return False
    removed = remove_stale_cookies_and_locks(profile_dir)
    mark_needs_rebind(profile_dir, reason=reason)
    if logger:
        logger.info(
            f"🔄 [ポータブル移行検知: {reason}] 古いDPAPI Cookies/ロック({len(removed)}件)を整理し、再バインドを予約しました。"
        )
    return True


def _domain_matches(domain: str, targets: tuple[str, ...]) -> bool:
    d = str(domain or "").strip().lower().lstrip(".")
    if not d:
        return False
    return any(d == t or d.endswith("." + t) for t in targets)


def _origin_matches(origin: str) -> bool:
    o = str(origin or "").strip().lower()
    if not o.startswith(("http://", "https://")):
        return False
    host = o.split("://", 1)[1].split("/", 1)[0].split(":", 1)[0]
    return _domain_matches(host, TARGET_ORIGIN_DOMAINS)


def _filter_target_cookies(cookies: list[dict]) -> list[dict]:
    out = []
    for c in cookies or []:
        if not isinstance(c, dict):
            continue
        if _domain_matches(c.get("domain", ""), TARGET_COOKIE_DOMAINS) and c.get("name"):
            out.append(c)
    return out


def _sanitize_cookie_for_playwright(c: dict) -> dict | None:
    name = str(c.get("name") or "").strip()
    if not name:
        return None
    val = str(c.get("value") if c.get("value") is not None else "")
    domain = str(c.get("domain") or "").strip()
    path = str(c.get("path") or "/").strip() or "/"
    if not domain:
        return None

    item: dict = {
        "name": name,
        "value": val,
        "domain": domain,
        "path": path,
    }
    if "httpOnly" in c:
        item["httpOnly"] = bool(c["httpOnly"])
    if "secure" in c:
        item["secure"] = bool(c["secure"])
    ss = str(c.get("sameSite") or "").strip().capitalize()
    if ss in ("Strict", "Lax", "None"):
        item["sameSite"] = ss
    exp = c.get("expires")
    if isinstance(exp, (int, float)) and exp > 0:
        item["expires"] = float(exp)
    return item


def is_logged_in_and_safe_to_save(
    page,
    cookies: list[dict],
    check_suspension_fn=None,
) -> tuple[bool, str]:
    """
    未ログイン画面・ログアウト画面・電話番号/SMS認証画面・凍結画面で
    既存の有効な portable_session.json を上書きしないための安全ガード。
    """
    target_cookies = _filter_target_cookies(cookies)
    has_auth_token = any(
        c.get("name") == "auth_token" and str(c.get("value") or "").strip()
        for c in target_cookies
    )
    if not has_auth_token:
        return False, "auth_token Cookieが存在しないため保護"

    if page is None:
        return False, "ページ未接続のため保護"

    try:
        cur_url = str(page.url or "").lower()
    except Exception:
        cur_url = ""

    if not cur_url or not any(dom in cur_url for dom in ("x.com", "twitter.com")):
        return False, f"対象ドメイン外のURL ({cur_url}) のため保護"

    for tok in UNSAFE_SESSION_URL_TOKENS:
        if tok in cur_url:
            return False, f"未ログイン/認証URL検知 ({tok}) のため上書き中止"

    if check_suspension_fn is not None:
        try:
            susp = check_suspension_fn(page)
            if susp:
                return False, f"凍結・制限検知 ({susp}) のため上書き中止"
        except Exception:
            pass

    try:
        body_text = str(page.inner_text("body") or "")
    except Exception:
        body_text = ""

    body_low = unicodedata.normalize("NFKC", body_text).lower()
    for kw in UNSAFE_SESSION_TEXT_TOKENS:
        if kw in body_low:
            # ホーム/投稿画面等でタイムライン本文中に偶然出た「ログイン」等との誤認を避けるため、
            # ログイン済みUI要素が存在するか併せて確認する
            if kw in ("sms", "ログイン", "xにログイン", "sign in to x"):
                continue
            return False, f"認証/制限テキスト検知 ({kw}) のため上書き中止"

    # ログイン済みUI要素が画面に存在するか確認
    has_logged_in_dom = False
    try:
        has_logged_in_dom = bool(
            page.evaluate(
                """() => {
                    const sels = [
                        '[data-testid="SideNav_AccountSwitcher_Button"]',
                        '[data-testid="AppTabBar_Home_Link"]',
                        '[data-testid="tweetTextarea_0"]',
                        '[data-testid="tweetButton"]',
                        'div[role="textbox"]',
                        'a[href="/compose/post"]',
                        'a[href="/home"]'
                    ];
                    return sels.some(s => Boolean(document.querySelector(s)));
                }"""
            )
        )
    except Exception:
        has_logged_in_dom = False

    if not has_logged_in_dom:
        # 例外として /home や /compose/post 上で最低限ログイン文字が無ければ許可
        if ("/home" in cur_url or "/compose/post" in cur_url) and ("xにログイン" not in body_low and "sign in to x" not in body_low):
            has_logged_in_dom = True

    if not has_logged_in_dom:
        return False, "ログイン済みUIを確認できないため既存セッションを保護"

    return True, "OK"


def save_portable_session_from_context(
    context,
    page,
    profile_dir: str,
    check_suspension_fn=None,
    logger=None,
) -> tuple[bool, str]:
    """
    Playwrightコンテキストから対象ドメインの全CookieとlocalStorageを取得し、
    安全ガード通過時のみ portable_session.json + fingerprint.json を原子的に保存する。
    """
    if context is None or not profile_dir:
        return False, "コンテキスト未初期化"

    try:
        state = context.storage_state()
        raw_cookies = state.get("cookies") or []
        raw_origins = state.get("origins") or []
    except Exception:
        try:
            raw_cookies = context.cookies(["https://x.com", "https://twitter.com"])
        except Exception:
            raw_cookies = []
        raw_origins = []

    target_cookies = _filter_target_cookies(raw_cookies)
    safe, reason = is_logged_in_and_safe_to_save(page, target_cookies, check_suspension_fn=check_suspension_fn)
    if not safe:
        if logger:
            logger.info(f"🛡️ [ポータブルセッション保護] 上書きをスキップしました: {reason}")
        return False, reason

    target_origins = []
    for org in raw_origins:
        if not isinstance(org, dict):
            continue
        o_url = str(org.get("origin") or "").strip()
        if not _origin_matches(o_url):
            continue
        ls_items = [
            {"name": str(it.get("name")), "value": str(it.get("value") if it.get("value") is not None else "")}
            for it in (org.get("localStorage") or [])
            if isinstance(it, dict) and it.get("name") is not None
        ]
        if ls_items:
            target_origins.append({"origin": o_url, "localStorage": ls_items})

    # storage_state に現在のページの localStorage が含まれない場合の補完（偽造なし・実ブラウザ値のみ）
    if page is not None:
        try:
            cur_origin = page.evaluate("() => window.location.origin")
            if _origin_matches(cur_origin) and not any(o["origin"].rstrip("/") == str(cur_origin).rstrip("/") for o in target_origins):
                ls_pairs = page.evaluate("() => Object.entries(window.localStorage || {})")
                if ls_pairs:
                    target_origins.append({
                        "origin": str(cur_origin),
                        "localStorage": [{"name": str(k), "value": str(v)} for k, v in ls_pairs],
                    })
        except Exception:
            pass

    payload = {
        "version": 1,
        "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "hostname": socket.gethostname(),
        "platform": platform.system(),
        "cookies": target_cookies,
        "origins": target_origins,
    }

    os.makedirs(profile_dir, exist_ok=True)
    target_path = os.path.join(profile_dir, PORTABLE_SESSION_FILENAME)
    tmp_path = f"{target_path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    os.replace(tmp_path, target_path)
    write_host_fingerprint(profile_dir)

    if logger:
        logger.info(
            f"💾 [ポータブルセッション保存] Cookie {len(target_cookies)}件 / localStorage {len(target_origins)}オリジンを保存しました。"
        )
    return True, f"Cookie {len(target_cookies)}件 / localStorage {len(target_origins)}オリジン"


def complete_profile_rebind_if_needed(
    context,
    profile_dir: str,
    logger=None,
) -> tuple[bool, dict]:
    """
    .portable_needs_rebind が存在する場合、portable_session.json から
    Cookie と localStorage を新しいPC/VPSのChromeコンテキストへ復元・再保存し、予約フラグを削除する。
    """
    flag_path = os.path.join(profile_dir, REBIND_FLAG_FILENAME)
    if not os.path.exists(flag_path):
        return False, {"restored": False}

    session = read_portable_session(profile_dir)
    if not session:
        write_host_fingerprint(profile_dir)
        clear_rebind_flag(profile_dir)
        return False, {"restored": False, "reason": "no_portable_session"}

    restored_cookies = 0
    restored_origins = 0

    raw_cookies = session.get("cookies") or []
    sanitized_cookies = []
    for c in raw_cookies:
        sc = _sanitize_cookie_for_playwright(c)
        if sc is not None:
            sanitized_cookies.append(sc)

    if sanitized_cookies:
        try:
            context.add_cookies(sanitized_cookies)
            restored_cookies = len(sanitized_cookies)
        except Exception:
            # 1件ずつフォールバック注入
            for sc in sanitized_cookies:
                try:
                    context.add_cookies([sc])
                    restored_cookies += 1
                except Exception:
                    pass

    raw_origins = session.get("origins") or []
    valid_origins = [
        o for o in raw_origins
        if isinstance(o, dict) and _origin_matches(o.get("origin", "")) and o.get("localStorage")
    ]
    if valid_origins:
        temp_page = None
        created_temp = False
        try:
            pages = context.pages
            temp_page = pages[0] if pages else context.new_page()
            created_temp = len(pages) == 0
            for org in valid_origins:
                o_url = str(org["origin"]).rstrip("/")
                pairs = [
                    [str(it.get("name")), str(it.get("value") if it.get("value") is not None else "")]
                    for it in org.get("localStorage", [])
                    if isinstance(it, dict) and it.get("name") is not None
                ]
                if not pairs:
                    continue
                ok_origin = False
                for probe_path in ("/robots.txt", "/favicon.ico", "/"):
                    try:
                        temp_page.goto(f"{o_url}{probe_path}", wait_until="domcontentloaded", timeout=12000)
                        temp_page.evaluate(
                            """(items) => {
                                for (const [k, v] of items) {
                                    try { window.localStorage.setItem(k, v); } catch (e) {}
                                }
                            }""",
                            pairs,
                        )
                        ok_origin = True
                        break
                    except Exception:
                        continue
                if ok_origin:
                    restored_origins += 1
        except Exception:
            pass
        finally:
            if created_temp and temp_page is not None:
                try:
                    temp_page.close()
                except Exception:
                    pass

    write_host_fingerprint(profile_dir)
    clear_rebind_flag(profile_dir)
    if logger:
        logger.info(
            f"✨ [DPAPI再バインド完了] portable_session.json から Cookie {restored_cookies}件 / localStorage {restored_origins}オリジン を新環境Chromeへ復元しました。"
        )
    return True, {
        "restored": True,
        "cookies": restored_cookies,
        "origins": restored_origins,
    }


# ============================================================
# Zip Slip 対策 ＆ パス安全検証
# ============================================================
def validate_zip_member_path(member_name: str, dest_root: str) -> str:
    """
    Zip Slip 攻撃（../ トラバーサル、絶対パス、ドライブレター、NULL文字、範囲外書き込み）を拒否し、
    安全な展開先絶対パスを返す。
    """
    raw = str(member_name or "")
    if not raw or "\x00" in raw:
        raise ValueError(f"不正なZIPパスを検出しました: {raw!r}")
    norm_slash = raw.replace("\\", "/")
    if norm_slash.startswith("/") or re.match(r"^[A-Za-z]:", norm_slash):
        raise ValueError(f"絶対パスを含むZIPエントリは許可されません: {raw}")
    parts = [p for p in norm_slash.split("/") if p not in ("", ".")]
    if any(p == ".." for p in parts):
        raise ValueError(f"親ディレクトリ参照(..)を含むZIPエントリは許可されません: {raw}")

    base_real = os.path.realpath(dest_root)
    target_path = os.path.realpath(os.path.join(base_real, *parts)) if parts else base_real
    if target_path != base_real and not target_path.startswith(base_real + os.sep):
        raise ValueError(f"展開先フォルダ外への書き込みを拒否しました: {raw}")
    return target_path


def _check_zip_archive_security(zf: zipfile.ZipFile) -> None:
    dummy_root = os.path.abspath(os.path.join(os.sep, "zip_sandbox_check"))
    for info in zf.infolist():
        mode = (info.external_attr >> 16) & 0o170000
        if mode == stat.S_IFLNK:
            raise ValueError(f"シンボリックリンクを含むZIPエントリは拒否されました: {info.filename}")
        validate_zip_member_path(info.filename, dummy_root)


# ============================================================
# アカウントExcel / 画像 / ロック状態ユーティリティ
# ============================================================
def read_accounts_table(app_dir: str) -> list[dict]:
    acc_path = os.path.join(app_dir, "アカウント情報.xlsx")
    if not os.path.isfile(acc_path) or not HAS_OPENPYXL:
        return []
    out: list[dict] = []
    wb = None
    try:
        wb = openpyxl.load_workbook(acc_path, data_only=True, read_only=True)
        ws = wb["アカウント情報"] if "アカウント情報" in wb.sheetnames else wb.active
        for r_idx, row in enumerate(ws.iter_rows(min_row=2, max_col=4, values_only=True), start=2):
            uid = str(row[0] or "").strip() if len(row) > 0 else ""
            pw = str(row[1] or "").strip() if len(row) > 1 else ""
            nm = str(row[2] or "").strip() if len(row) > 2 else ""
            tok = str(row[3] or "").strip() if len(row) > 3 else ""
            if not uid and not nm:
                continue
            out.append({
                "row": r_idx,
                "account_id": uid,
                "clean_id": normalize_id(uid or nm),
                "password": pw,
                "name": nm or uid,
                "auth_token": tok,
            })
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass
    return out


def find_account_excel_path(app_dir: str, account_id: str) -> str | None:
    clean = sanitize_profile_name(account_id)
    candidates = [f"{clean}.xlsx", f"@{clean}.xlsx", f"tweets_{clean}.xlsx"]
    for fn in candidates:
        p = os.path.join(app_dir, fn)
        if os.path.isfile(p):
            return p
    # 大文字小文字違い検索
    low_cands = {c.lower() for c in candidates}
    try:
        for fn in os.listdir(app_dir):
            if fn.lower() in low_cands and os.path.isfile(os.path.join(app_dir, fn)):
                return os.path.join(app_dir, fn)
    except OSError:
        pass
    return None


def list_exportable_accounts(app_dir: str) -> list[dict]:
    """アカウント情報.xlsx と browser_sessions/ の両方から書き出し対象一覧を組み立てる"""
    rows = read_accounts_table(app_dir)
    by_clean: dict[str, dict] = {}
    for r in rows:
        cid = r["clean_id"]
        if not cid:
            continue
        pdir, pname = resolve_profile_dir_existing(app_dir, cid)
        ex_path = find_account_excel_path(app_dir, cid)
        by_clean[cid] = {
            "account_id": r["account_id"],
            "clean_id": cid,
            "name": r["name"],
            "account_row": {
                "account_id": r["account_id"],
                "password": r["password"],
                "name": r["name"],
                "auth_token": r["auth_token"],
            },
            "profile_dir": pdir,
            "profile_dir_name": pname,
            "excel_path": ex_path,
            "has_portable_session": bool(pdir and has_portable_session(pdir)),
        }

    # browser_sessions 内にあるが アカウント情報.xlsx に未登録のプロファイルも対象にする
    s_root = get_sessions_root(app_dir)
    if os.path.isdir(s_root):
        for entry in sorted(os.listdir(s_root)):
            if entry == "_AI_DEDICATED_WINDOW":
                continue
            full = os.path.join(s_root, entry)
            if not os.path.isdir(full):
                continue
            cid = normalize_id(entry.lstrip("_"))
            if not cid or cid in by_clean:
                continue
            ex_path = find_account_excel_path(app_dir, cid)
            by_clean[cid] = {
                "account_id": f"@{cid}",
                "clean_id": cid,
                "name": cid,
                "account_row": {
                    "account_id": f"@{cid}",
                    "password": "",
                    "name": cid,
                    "auth_token": "",
                },
                "profile_dir": os.path.abspath(full),
                "profile_dir_name": entry,
                "excel_path": ex_path,
                "has_portable_session": has_portable_session(full),
            }
    return list(by_clean.values())


def is_profile_locked_or_open(app_dir: str, profile_dir: str | None, clean_id: str) -> bool:
    active_file = os.path.join(app_dir, "bot_active_profile.txt")
    if os.path.isfile(active_file):
        try:
            with open(active_file, "r", encoding="utf-8") as f:
                act = normalize_id(f.read())
            if act and act == normalize_id(clean_id):
                return True
        except Exception:
            pass
    if profile_dir and os.path.isdir(profile_dir):
        for lk in PROFILE_LOCK_FILENAMES:
            if os.path.exists(os.path.join(profile_dir, lk)) or os.path.islink(os.path.join(profile_dir, lk)):
                return True
    return False


def _collect_account_images_for_export(
    app_dir: str,
    clean_id: str,
    excel_path: str | None,
) -> tuple[list[tuple[str, str]], dict[str, str]]:
    """
    アカウント専用画像フォルダ(images/<clean_id>等)と、アカウントExcel内で参照されている画像/フォルダを収集し、
    ([(disk_path, zip_rel_path), ...], image_ref_remap_dict) を返す。
    """
    collected: dict[str, str] = {}  # abs_disk -> zip_rel
    remap: dict[str, str] = {}      # raw_excel_ref -> target_rel_under_images_or_app

    images_root = os.path.join(app_dir, "images")
    safe_id = sanitize_profile_name(clean_id)

    def _add_dir(folder_abs: str, zip_prefix: str):
        for r, _dirs, files in os.walk(folder_abs):
            for fn in files:
                fp = os.path.abspath(os.path.join(r, fn))
                rel = os.path.relpath(fp, folder_abs).replace("\\", "/")
                collected[fp] = f"{zip_prefix}/{rel}"

    # 1. 専用画像フォルダ images/<clean_id> / images/@<clean_id>
    for cand in (safe_id, f"@{safe_id}"):
        d = os.path.join(images_root, cand)
        if os.path.isdir(d):
            _add_dir(os.path.abspath(d), f"data/images/{cand}")

    # 2. Excel内の画像パス列をスキャン
    if excel_path and os.path.isfile(excel_path) and HAS_OPENPYXL:
        wb = None
        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
            for sname in wb.sheetnames:
                ws = wb[sname]
                img_col = None
                for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=min(35, ws.max_row), values_only=True), start=1):
                    for c_idx, val in enumerate(row, start=1):
                        sval = str(val or "").strip()
                        if sval in ("画像パス", "画像", "画像フォルダ", "image_path", "image"):
                            img_col = c_idx
                            header_r = r_idx
                            break
                    if img_col:
                        break
                if not img_col:
                    continue
                for row in ws.iter_rows(min_row=header_r + 1, min_col=img_col, max_col=img_col, values_only=True):
                    raw_val = str(row[0] or "").strip().strip('"').strip("'")
                    if not raw_val or raw_val in ("(なし)", "なし", "none", "None"):
                        continue
                    # 相対フォルダ名 / images配下 / 絶対ファイルまたはフォルダ
                    cand_paths = [
                        raw_val,
                        os.path.join(app_dir, raw_val),
                        os.path.join(images_root, raw_val),
                    ]
                    for cp in cand_paths:
                        if os.path.isdir(cp):
                            abs_d = os.path.abspath(cp)
                            # images配下ならそのサブパスを保持、外部フォルダなら images/<safe_id>_imported/<basename>
                            try:
                                rel_from_img = os.path.relpath(abs_d, os.path.abspath(images_root))
                            except Exception:
                                rel_from_img = ".."
                            if not rel_from_img.startswith(".."):
                                rel_clean = rel_from_img.replace("\\", "/")
                                _add_dir(abs_d, f"data/images/{rel_clean}")
                                remap[raw_val] = f"images/{rel_clean}"
                            else:
                                folder_nm = os.path.basename(abs_d) or safe_id
                                _add_dir(abs_d, f"data/images/{safe_id}_ext/{folder_nm}")
                                remap[raw_val] = f"images/{safe_id}_ext/{folder_nm}"
                            break
                        if os.path.isfile(cp):
                            abs_f = os.path.abspath(cp)
                            try:
                                rel_from_img = os.path.relpath(abs_f, os.path.abspath(images_root))
                            except Exception:
                                rel_from_img = ".."
                            if not rel_from_img.startswith(".."):
                                rel_clean = rel_from_img.replace("\\", "/")
                                collected[abs_f] = f"data/images/{rel_clean}"
                                remap[raw_val] = f"images/{rel_clean}"
                            else:
                                fn = os.path.basename(abs_f)
                                collected[abs_f] = f"data/images/{safe_id}_ext/{fn}"
                                remap[raw_val] = f"images/{safe_id}_ext/{fn}"
                            break
        except Exception:
            pass
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

    return list(collected.items()), remap


def export_account_zip(
    app_dir: str,
    target_clean_id: str,
    out_zip_path: str,
    allow_locked_copy: bool = False,
    logger=None,
) -> dict:
    """
    1アカウント分のプロファイル（キャッシュ・ロック除外）＋ポータブルセッション＋Excel/画像/設定を
    1つの .zip に書き出す。
    """
    accounts = list_exportable_accounts(app_dir)
    cid = normalize_id(target_clean_id)
    acc = next((a for a in accounts if a["clean_id"] == cid), None)
    if acc is None:
        raise ValueError(f"対象アカウント「{target_clean_id}」が見つかりません。")

    profile_dir = acc.get("profile_dir")
    profile_dir_name = acc.get("profile_dir_name") or sanitize_profile_name(cid)
    excel_path = acc.get("excel_path")

    # portable_session.json 情報
    ps_data = read_portable_session(profile_dir) if profile_dir else None
    cookie_count = len(ps_data.get("cookies") or []) if ps_data else 0
    origin_list = [
        str(o.get("origin") or "")
        for o in (ps_data.get("origins") or [])
        if isinstance(o, dict) and o.get("origin")
    ] if ps_data else []

    paused_flag = False
    paused_path = os.path.join(app_dir, "paused_accounts.json")
    if os.path.isfile(paused_path):
        try:
            with open(paused_path, "r", encoding="utf-8") as f:
                arr = json.load(f)
            if isinstance(arr, list):
                paused_flag = cid in {normalize_id(x) for x in arr}
        except Exception:
            pass

    data_files: list[str] = []
    profile_files_count = 0
    skipped_files_count = 0

    img_items, img_remap = _collect_account_images_for_export(app_dir, cid, excel_path)

    os.makedirs(os.path.dirname(os.path.abspath(out_zip_path)), exist_ok=True)
    tmp_zip = f"{out_zip_path}.tmp"

    try:
        with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            # 1. profile/
            if profile_dir and os.path.isdir(profile_dir):
                for root, dirs, files in os.walk(profile_dir):
                    # キャッシュ系ディレクトリは枝刈り
                    dirs[:] = [
                        d for d in dirs
                        if d.lower() not in PROFILE_CACHE_DIR_NAMES
                    ]
                    for fn in files:
                        full = os.path.join(root, fn)
                        rel_posix = os.path.relpath(full, profile_dir).replace("\\", "/")
                        if _should_skip_profile_file_on_export(rel_posix):
                            skipped_files_count += 1
                            continue
                        try:
                            zf.write(full, f"profile/{rel_posix}")
                            profile_files_count += 1
                        except (PermissionError, OSError):
                            if not allow_locked_copy:
                                raise
                            skipped_files_count += 1

            # 2. data/ (Excel)
            excel_arc = ""
            if excel_path and os.path.isfile(excel_path):
                excel_arc = f"data/{os.path.basename(excel_path)}"
                zf.write(excel_path, excel_arc)
                data_files.append(excel_arc)

            # 3. data/images/
            image_arcs: list[str] = []
            for disk_p, arc_p in img_items:
                if os.path.isfile(disk_p):
                    zf.write(disk_p, arc_p)
                    image_arcs.append(arc_p)

            # 4. data/meta/ (ai_post_history slice, image_history slice, session_status entry)
            meta_payload: dict = {}
            ai_hist_path = os.path.join(app_dir, "ai_post_history.json")
            if os.path.isfile(ai_hist_path):
                try:
                    with open(ai_hist_path, "r", encoding="utf-8") as f:
                        ah = json.load(f)
                    if isinstance(ah, dict) and cid in ah:
                        meta_payload["ai_post_history"] = ah[cid]
                except Exception:
                    pass
            img_hist_path = os.path.join(app_dir, "image_history.json")
            if os.path.isfile(img_hist_path) and image_arcs:
                try:
                    with open(img_hist_path, "r", encoding="utf-8") as f:
                        ih = json.load(f)
                    if isinstance(ih, dict):
                        bundled_names = {os.path.basename(p) for p in image_arcs}
                        meta_payload["image_history"] = {
                            k: [rec for rec in v if normalize_id(rec.get("account", "")) == cid]
                            for k, v in ih.items()
                            if k in bundled_names and isinstance(v, list)
                        }
                except Exception:
                    pass
            ss_path = os.path.join(app_dir, "session_status.json")
            if os.path.isfile(ss_path):
                try:
                    with open(ss_path, "r", encoding="utf-8") as f:
                        ss = json.load(f)
                    if isinstance(ss, dict) and cid in ss:
                        meta_payload["session_status"] = ss[cid]
                except Exception:
                    pass
            if meta_payload:
                meta_arc = "data/meta/account_meta.json"
                zf.writestr(meta_arc, json.dumps(meta_payload, ensure_ascii=False, indent=2))
                data_files.append(meta_arc)

            manifest = {
                "format_version": MANIFEST_FORMAT_VERSION,
                "exported_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "source_host": socket.gethostname(),
                "source_platform": platform.system(),
                "source_app_dir": os.path.abspath(app_dir),
                "account_id": acc["account_id"],
                "clean_id": cid,
                "name": acc["name"],
                "account_row": acc["account_row"],
                "paused": paused_flag,
                "profile_dir_name": profile_dir_name,
                "has_portable_session": bool(ps_data),
                "cookie_count": cookie_count,
                "local_storage_origins": origin_list,
                "profile_files_count": profile_files_count,
                "excel_file": excel_arc,
                "data_files": data_files,
                "image_files": image_arcs,
                "image_ref_remap": img_remap,
            }
            zf.writestr(MANIFEST_FILENAME, json.dumps(manifest, ensure_ascii=False, indent=2))

        os.replace(tmp_zip, out_zip_path)
    except Exception:
        if os.path.exists(tmp_zip):
            try:
                os.remove(tmp_zip)
            except Exception:
                pass
        raise

    if logger:
        logger.info(
            f"📤 [アカウント書き出し完了] {acc['account_id']} -> {os.path.basename(out_zip_path)} "
            f"(ポータブルセッション={'あり' if ps_data else 'なし'}, Cookie={cookie_count}件, 画像={len(image_arcs)}枚)"
        )
    return manifest


def inspect_account_zip(zip_path: str, app_dir: str) -> dict:
    """
    取り込み前プレビュー用: Zip Slip検証を行ったうえで account_manifest.json と既存競合状態を返す。
    """
    if not os.path.isfile(zip_path):
        raise FileNotFoundError(f"ZIPファイルが見つかりません: {zip_path}")

    with zipfile.ZipFile(zip_path, "r") as zf:
        _check_zip_archive_security(zf)
        names = set(zf.namelist())
        if MANIFEST_FILENAME not in names:
            raise ValueError(f"有効なアカウント書き出しZIPではありません（{MANIFEST_FILENAME} が見つかりません）。")
        raw_manifest = zf.read(MANIFEST_FILENAME).decode("utf-8")
        manifest = json.loads(raw_manifest)
        if not isinstance(manifest, dict):
            raise ValueError(f"{MANIFEST_FILENAME} の形式が不正です。")

    cid = normalize_id(manifest.get("clean_id") or manifest.get("account_id") or "")
    if not cid:
        raise ValueError("account_manifest.json に account_id が含まれていません。")

    existing_accounts = read_accounts_table(app_dir)
    exists_in_accounts = any(a["clean_id"] == cid for a in existing_accounts)
    existing_profile_dir, existing_profile_name = resolve_profile_dir_existing(app_dir, cid)
    existing_excel = find_account_excel_path(app_dir, cid)

    return {
        "manifest": manifest,
        "clean_id": cid,
        "exists_in_accounts": exists_in_accounts,
        "exists_profile": bool(existing_profile_dir),
        "existing_profile_name": existing_profile_name,
        "existing_excel": os.path.basename(existing_excel) if existing_excel else "",
    }


def upsert_account_in_excel(app_dir: str, account_row: dict) -> str:
    """
    本体の アカウント情報.xlsx に対して、他アカウントの行や既存列（5列目以降等）を壊さずに Upsert する。
    戻り値: "updated" または "inserted"
    """
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl が読み込めないため アカウント情報.xlsx を更新できません。")

    acc_path = os.path.join(app_dir, "アカウント情報.xlsx")
    uid = str(account_row.get("account_id") or "").strip()
    pw = str(account_row.get("password") or "")
    nm = str(account_row.get("name") or uid)
    tok = str(account_row.get("auth_token") or "")
    target_cid = normalize_id(uid)
    if not target_cid:
        raise ValueError("アカウントIDが空です。")

    if os.path.isfile(acc_path):
        wb = openpyxl.load_workbook(acc_path)
        ws = wb["アカウント情報"] if "アカウント情報" in wb.sheetnames else wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "アカウント情報"
        for idx, h in enumerate(["アカウントID", "アカウントpw", "アカウント名", "auth_token"], 1):
            ws.cell(1, idx, h)

    matched_row = None
    last_nonempty_row = 1
    for r in range(2, ws.max_row + 1):
        row_has_val = any(ws.cell(r, c).value not in (None, "") for c in range(1, max(ws.max_column, 4) + 1))
        if row_has_val:
            last_nonempty_row = r
        cell_uid = str(ws.cell(r, 1).value or "").strip()
        if cell_uid and normalize_id(cell_uid) == target_cid:
            matched_row = r
            break

    if matched_row is not None:
        ws.cell(matched_row, 1, uid)
        ws.cell(matched_row, 2, pw)
        ws.cell(matched_row, 3, nm)
        ws.cell(matched_row, 4, tok)
        action = "updated"
    else:
        insert_row = last_nonempty_row + 1
        ws.cell(insert_row, 1, uid)
        ws.cell(insert_row, 2, pw)
        ws.cell(insert_row, 3, nm)
        ws.cell(insert_row, 4, tok)
        action = "inserted"

    wb.save(acc_path)
    return action


def _rewrite_excel_paths_after_import(
    excel_path: str,
    app_dir: str,
    source_app_dir: str,
    image_ref_remap: dict[str, str],
) -> int:
    """
    取り込んだExcelファイル内の画像パスやプロファイルパス参照を現在の環境に合わせて自動補正する。
    """
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return 0

    fixed_count = 0
    wb = openpyxl.load_workbook(excel_path)
    try:
        norm_src = os.path.normpath(source_app_dir).rstrip("\\/") if source_app_dir else ""
        for sname in wb.sheetnames:
            ws = wb[sname]
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    val = ws.cell(r, c).value
                    if not isinstance(val, str) or not val.strip():
                        continue
                    raw = val.strip()
                    new_val = None

                    # 1. image_ref_remap に完全一致
                    if raw in image_ref_remap:
                        mapped = image_ref_remap[raw].replace("/", os.sep)
                        if mapped != raw:
                            new_val = mapped
                    # 2. 元環境の app_dir プレフィックスを含む絶対パス
                    elif norm_src and (raw.lower().startswith(norm_src.lower() + "\\") or raw.lower().startswith(norm_src.lower() + "/")):
                        rel = raw[len(norm_src) + 1:].replace("\\", "/").lstrip("/")
                        if rel.lower().startswith(("images/", "browser_sessions/", "chrome_profiles/")):
                            new_val = rel.replace("/", os.sep)
                        else:
                            new_val = os.path.join(app_dir, rel.replace("/", os.sep))
                    # 3. 文字列中に images / browser_sessions / chrome_profiles の旧絶対パスが含まれる場合
                    elif (":\\" in raw or raw.startswith("/")):
                        m_img = re.search(r'(?:^|[\\/])(images[\\/].+)$', raw, flags=re.IGNORECASE)
                        m_prof = re.search(r'(?:^|[\\/])((?:browser_sessions|chrome_profiles)[\\/].+)$', raw, flags=re.IGNORECASE)
                        if m_img:
                            new_val = m_img.group(1).replace("\\", os.sep).replace("/", os.sep)
                        elif m_prof:
                            sub_rel = m_prof.group(1).replace("\\", os.sep).replace("/", os.sep)
                            # 現在のセッションルート名に合わせて補正
                            cur_root_name = os.path.basename(get_sessions_root(app_dir))
                            parts_p = sub_rel.split(os.sep, 1)
                            if len(parts_p) == 2:
                                new_val = os.path.join(cur_root_name, parts_p[1])
                            else:
                                new_val = sub_rel

                    if new_val and new_val != raw:
                        ws.cell(r, c, new_val)
                        fixed_count += 1
        if fixed_count > 0:
            wb.save(excel_path)
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return fixed_count


def import_account_zip(
    zip_path: str,
    app_dir: str,
    overwrite_mode: str = "overwrite_all",
    logger=None,
) -> dict:
    """
    アカウント .zip を安全検証（Zip Slip対策）のうえ復元する。
    overwrite_mode:
      - "overwrite_all": 既存プロファイル・Excel・アカウント行をすべて最新で上書き
      - "profile_only": プロファイル＆アカウント行のみ更新（既存Excelは維持）
    """
    preview = inspect_account_zip(zip_path, app_dir)
    manifest = preview["manifest"]
    cid = preview["clean_id"]
    account_row = dict(manifest.get("account_row") or {})
    if not account_row.get("account_id"):
        account_row["account_id"] = manifest.get("account_id") or f"@{cid}"

    sessions_root = get_sessions_root(app_dir)
    os.makedirs(sessions_root, exist_ok=True)
    # 既存プロファイル名があればそちらへ、無ければマニフェストまたは clean_id へ復元
    raw_prof_name = sanitize_profile_name(manifest.get("profile_dir_name") or cid)
    if str(manifest.get("profile_dir_name") or "").startswith("_"):
        raw_prof_name = f"_{sanitize_profile_name(str(manifest['profile_dir_name']).lstrip('_'))}"
    existing_prof, existing_name = resolve_profile_dir_existing(app_dir, cid)
    target_prof_name = existing_name if existing_prof else raw_prof_name
    target_prof_dir = os.path.abspath(os.path.join(sessions_root, target_prof_name))

    restored_profile_files = 0
    skipped_stale_cookies = 0
    restored_excel = ""
    excel_skipped = False
    restored_images = 0
    rewritten_paths = 0

    with zipfile.ZipFile(zip_path, "r") as zf:
        _check_zip_archive_security(zf)

        # 1. profile/ 復元（上書き時は既存プロファイルをバックアップ無しでクリーン再構築 or 上書き）
        if overwrite_mode in ("overwrite_all", "profile_only") and os.path.isdir(target_prof_dir):
            # 古い暗号化 Cookies / ロック をまず確実に削除
            remove_stale_cookies_and_locks(target_prof_dir)

        for info in zf.infolist():
            norm_name = info.filename.replace("\\", "/")
            if info.is_dir():
                continue

            if norm_name.startswith("profile/"):
                rel = norm_name[len("profile/"):]
                if not rel:
                    continue
                if _is_stale_cookie_relpath(rel) or _is_lock_relpath(rel) or rel == REBIND_FLAG_FILENAME:
                    skipped_stale_cookies += 1
                    continue
                dest = validate_zip_member_path(rel, target_prof_dir)
                os.makedirs(os.path.dirname(dest), exist_ok=True)
                with zf.open(info, "r") as src_f, open(dest, "wb") as dst_f:
                    shutil.copyfileobj(src_f, dst_f)
                restored_profile_files += 1

            elif norm_name.startswith("data/images/"):
                rel_img = norm_name[len("data/images/"):]
                if not rel_img:
                    continue
                images_root = os.path.join(app_dir, "images")
                os.makedirs(images_root, exist_ok=True)
                dest_img = validate_zip_member_path(rel_img, images_root)
                os.makedirs(os.path.dirname(dest_img), exist_ok=True)
                with zf.open(info, "r") as src_f, open(dest_img, "wb") as dst_f:
                    shutil.copyfileobj(src_f, dst_f)
                restored_images += 1

            elif norm_name.startswith("data/") and not norm_name.startswith("data/meta/") and norm_name.lower().endswith(".xlsx"):
                excel_rel = os.path.basename(norm_name[len("data/"):])
                if not excel_rel:
                    continue
                dest_excel = validate_zip_member_path(excel_rel, app_dir)
                if overwrite_mode == "profile_only" and os.path.isfile(dest_excel):
                    excel_skipped = True
                else:
                    os.makedirs(os.path.dirname(dest_excel), exist_ok=True)
                    with zf.open(info, "r") as src_f, open(dest_excel, "wb") as dst_f:
                        shutil.copyfileobj(src_f, dst_f)
                    restored_excel = excel_rel
                    rewritten_paths += _rewrite_excel_paths_after_import(
                        dest_excel,
                        app_dir=app_dir,
                        source_app_dir=str(manifest.get("source_app_dir") or ""),
                        image_ref_remap=dict(manifest.get("image_ref_remap") or {}),
                    )

            elif norm_name == "data/meta/account_meta.json":
                try:
                    meta_obj = json.loads(zf.read(info).decode("utf-8"))
                    if isinstance(meta_obj, dict):
                        if "ai_post_history" in meta_obj:
                            ah_path = os.path.join(app_dir, "ai_post_history.json")
                            ah = {}
                            if os.path.isfile(ah_path):
                                try:
                                    with open(ah_path, "r", encoding="utf-8") as f:
                                        ah = json.load(f)
                                except Exception:
                                    ah = {}
                            if isinstance(ah, dict):
                                ah[cid] = meta_obj["ai_post_history"]
                                with open(ah_path, "w", encoding="utf-8") as f:
                                    json.dump(ah, f, ensure_ascii=False, indent=2)
                        if "image_history" in meta_obj and isinstance(meta_obj["image_history"], dict):
                            ih_path = os.path.join(app_dir, "image_history.json")
                            ih = {}
                            if os.path.isfile(ih_path):
                                try:
                                    with open(ih_path, "r", encoding="utf-8") as f:
                                        ih = json.load(f)
                                except Exception:
                                    ih = {}
                            if isinstance(ih, dict):
                                for img_fn, recs in meta_obj["image_history"].items():
                                    existing_recs = [r for r in (ih.get(img_fn) or []) if normalize_id(r.get("account", "")) != cid]
                                    ih[img_fn] = existing_recs + list(recs)
                                with open(ih_path, "w", encoding="utf-8") as f:
                                    json.dump(ih, f, ensure_ascii=False, indent=2)
                        if "session_status" in meta_obj:
                            ss_path = os.path.join(app_dir, "session_status.json")
                            ss = {}
                            if os.path.isfile(ss_path):
                                try:
                                    with open(ss_path, "r", encoding="utf-8") as f:
                                        ss = json.load(f)
                                except Exception:
                                    ss = {}
                            if isinstance(ss, dict):
                                ss[cid] = meta_obj["session_status"]
                                with open(ss_path, "w", encoding="utf-8") as f:
                                    json.dump(ss, f, ensure_ascii=False, indent=2)
                except Exception:
                    pass

    # 2. 再バインド設定（古いDPAPI Cookiesとロック除去 + .portable_needs_rebind 作成）
    os.makedirs(target_prof_dir, exist_ok=True)
    remove_stale_cookies_and_locks(target_prof_dir)
    mark_needs_rebind(target_prof_dir, reason=f"imported_from:{manifest.get('source_host', '')}")

    # 3. アカウント情報.xlsx への Upsert
    upsert_action = upsert_account_in_excel(app_dir, account_row)

    # 4. paused_accounts.json 同期
    paused_path = os.path.join(app_dir, "paused_accounts.json")
    try:
        paused_arr = []
        if os.path.isfile(paused_path):
            with open(paused_path, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, list):
                paused_arr = loaded
        paused_set = {normalize_id(x) for x in paused_arr if str(x).strip()}
        if manifest.get("paused"):
            paused_set.add(cid)
        else:
            paused_set.discard(cid)
        with open(paused_path, "w", encoding="utf-8") as f:
            json.dump(sorted(paused_set), f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    result = {
        "account_id": account_row.get("account_id", ""),
        "clean_id": cid,
        "profile_dir": target_prof_dir,
        "profile_dir_name": target_prof_name,
        "restored_profile_files": restored_profile_files,
        "skipped_stale_cookies": skipped_stale_cookies,
        "has_portable_session": has_portable_session(target_prof_dir),
        "cookie_count": len((read_portable_session(target_prof_dir) or {}).get("cookies") or []),
        "restored_excel": restored_excel,
        "excel_skipped": excel_skipped,
        "restored_images": restored_images,
        "rewritten_paths": rewritten_paths,
        "upsert_action": upsert_action,
        "rebind_armed": True,
    }
    if logger:
        logger.info(
            f"📥 [アカウント取り込み完了] {result['account_id']} "
            f"(アカウント表={upsert_action} / プロファイル={target_prof_name} / "
            f"再バインド予約=ON / Excel={restored_excel or ('既存維持' if excel_skipped else 'なし')} / 画像={restored_images}枚)"
        )
    return result
