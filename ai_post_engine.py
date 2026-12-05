#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AIポスト生成＆AI専用固定Chromeウィンドウ連携エンジン
====================================================
- 固定ポストとは完全に分離された「AIポスト」シート向けの投稿生成モジュール
- 19種AIエンジン対応（グループ① 7種 ➔ グループ② 13種、gemini重複統合＋旧talkai互換）:
  ① ログイン・API不要グループ（常時候補 7種）:
     duckai ➔ gemini ➔ venice ➔ plai ➔ deepai ➔ copilot ➔ pollinations
  ② その他（APIキー設定済み / ローカル起動中 / 開いているタブのみ対象・13種）:
     groq ➔ gemini ➔ chatgpt ➔ grok ➔ claude ➔ perplexity ➔ deepseek ➔
     qwen ➔ mistral ➔ openrouter ➔ ollama ➔ lmstudio ➔ chrome_builtin
- AI専用ウィンドウ (browser_sessions/_AI_DEDICATED_WINDOW, CDP port 9333) は
  各Xアカウントのブラウザウィンドウとは完全に分離された「固定ウィンドウ」として運用
"""

import os
import re
import sys
import json
import time
import glob
import socket
import shutil
import random
import threading
import subprocess
import urllib.request
import urllib.parse
import urllib.error
import http.cookiejar
import hashlib
import unicodedata
from datetime import datetime

# ① ログイン・API不要グループ（常時候補 7種）
NO_LOGIN_AI_ENGINES = [
    "duckai",
    "gemini",
    "venice",
    "plai",
    "deepai",
    "copilot",
    "pollinations",
]

# ② その他グループ（APIキー設定済み / ローカル起動中 / 開いているタブのみ対象・13種）
CONDITIONAL_AI_ENGINES = [
    "groq",
    "gemini",
    "chatgpt",
    "grok",
    "claude",
    "perplexity",
    "deepseek",
    "qwen",
    "mistral",
    "openrouter",
    "ollama",
    "lmstudio",
    "chrome_builtin",
]

LEGACY_AI_ENGINES = {"talkai"}

SUPPORTED_AI_ENGINES = [
    "duckai",
    "gemini",
    "venice",
    "plai",
    "deepai",
    "copilot",
    "pollinations",
    "groq",
    "chatgpt",
    "grok",
    "claude",
    "perplexity",
    "deepseek",
    "qwen",
    "mistral",
    "openrouter",
    "ollama",
    "lmstudio",
    "chrome_builtin",
]

ALL_RECOGNIZED_ENGINES = set(SUPPORTED_AI_ENGINES) | LEGACY_AI_ENGINES

AI_WINDOW_PROFILE_NAME = "_AI_DEDICATED_WINDOW"
AI_WINDOW_CDP_PORT = 9333

DEFAULT_MODELS = {
    "groq": "llama-3.3-70b-versatile",
    "gemini": "gemini-2.5-flash",
    "duckai": "gpt-4o-mini",
    "venice": "venice-uncensored",
    "plai": "free",
    "deepai": "standard",
    "pollinations": "openai",
    "talkai": "gpt-4o-mini",
    "chatgpt": "gpt-4o-mini",
    "qwen": "qwen-plus",
    "mistral": "mistral-small-latest",
    "grok": "grok-3-mini",
    "deepseek": "deepseek-chat",
    "claude": "claude-3-5-haiku-latest",
    "perplexity": "sonar",
    "copilot": "copilot-web",
    "openrouter": "meta-llama/llama-3.3-70b-instruct:free",
    "ollama": "llama3.2",
    "lmstudio": "local-model",
    "chrome_builtin": "chrome-prompt-api",
}

ENV_KEY_MAP = {
    "groq": ["GROQ_API_KEY"],
    "gemini": ["GEMINI_API_KEY", "GOOGLE_API_KEY"],
    "venice": ["VENICE_API_KEY"],
    "plai": ["PLAI_API_KEY"],
    "deepai": ["DEEPAI_API_KEY"],
    "pollinations": ["POLLINATIONS_API_KEY"],
    "chatgpt": ["OPENAI_API_KEY"],
    "qwen": ["DASHSCOPE_API_KEY", "QWEN_API_KEY"],
    "mistral": ["MISTRAL_API_KEY"],
    "grok": ["XAI_API_KEY", "GROK_API_KEY"],
    "deepseek": ["DEEPSEEK_API_KEY"],
    "claude": ["ANTHROPIC_API_KEY", "CLAUDE_API_KEY"],
    "perplexity": ["PERPLEXITY_API_KEY", "PPLX_API_KEY"],
    "openrouter": ["OPENROUTER_API_KEY"],
}

WEB_CHAT_URLS = {
    "chatgpt": "https://chatgpt.com/",
    "gemini": "https://gemini.google.com/app",
    "claude": "https://claude.ai/new",
    "grok": "https://grok.com/",
    "deepseek": "https://chat.deepseek.com/",
    "qwen": "https://chat.qwen.ai/",
    "mistral": "https://chat.mistral.ai/chat",
    "perplexity": "https://www.perplexity.ai/",
    "copilot": "https://copilot.microsoft.com/",
    "duckai": "https://duck.ai/",
    "venice": "https://venice.ai/chat",
    "plai": "https://plai.chat/",
    "deepai": "https://deepai.org/chat",
    "pollinations": "https://pollinations.ai/",
    "talkai": "https://talkai.info/ja/",
    "groq": "https://console.groq.com/playground",
    "openrouter": "https://openrouter.ai/chat",
    "chrome_builtin": "about:blank",
}

ENGINE_TAB_DOMAINS = {
    "groq": ("console.groq.com", "groq.com"),
    "gemini": ("gemini.google.com",),
    "chatgpt": ("chatgpt.com", "chat.openai.com"),
    "grok": ("grok.com", "x.com/i/grok"),
    "claude": ("claude.ai",),
    "perplexity": ("perplexity.ai",),
    "deepseek": ("chat.deepseek.com",),
    "qwen": ("chat.qwen.ai", "tongyi.aliyun.com"),
    "mistral": ("chat.mistral.ai",),
    "openrouter": ("openrouter.ai",),
    "plai": ("plai.chat",),
    "pollinations": ("pollinations.ai",),
    "copilot": ("copilot.microsoft.com",),
    "duckai": ("duck.ai",),
    "venice": ("venice.ai",),
    "deepai": ("deepai.org",),
}

WEB_ONLY_OR_WEB_FIRST_ENGINES = {
    "duckai",
    "venice",
    "plai",
    "deepai",
    "copilot",
    "talkai",
    "chrome_builtin",
}


def get_app_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def get_ai_window_profile_dir(app_dir: str | None = None) -> str:
    base = app_dir or get_app_dir()
    path = os.path.join(base, "browser_sessions", AI_WINDOW_PROFILE_NAME)
    os.makedirs(path, exist_ok=True)
    return os.path.abspath(path)


def find_browser_executable() -> str | None:
    candidates = []
    if sys.platform == "win32":
        for env_key in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_key)
            if base:
                candidates.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))
                candidates.append(os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"))
        for cmd_name in ("chrome.exe", "chrome", "msedge.exe"):
            found = shutil.which(cmd_name)
            if found:
                candidates.append(found)
    else:
        for cmd_name in ("google-chrome", "chromium", "chromium-browser"):
            found = shutil.which(cmd_name)
            if found:
                candidates.append(found)
    for p in candidates:
        if p and os.path.isfile(p):
            return p
    return None


def is_ai_window_alive(port: int = AI_WINDOW_CDP_PORT) -> bool:
    try:
        with socket.create_connection(("127.0.0.1", int(port)), timeout=0.25):
            pass
    except Exception:
        return False
    try:
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with opener.open(f"http://127.0.0.1:{int(port)}/json/version", timeout=0.6) as resp:
            return resp.status == 200
    except Exception:
        return False


def ensure_fixed_ai_chrome_window(
    app_dir: str | None = None,
    port: int = AI_WINDOW_CDP_PORT,
    initial_url: str | None = None,
    logger=None,
) -> bool:
    """
    AI専用Chromeウィンドウ (browser_sessions/_AI_DEDICATED_WINDOW) を
    他アカウントとは完全に分離された固定ウィンドウとして起動・維持する。
    すでに起動済みなら新規起動せず既存固定ウィンドウを再利用する。
    """
    if is_ai_window_alive(port):
        return True

    exe = find_browser_executable()
    if not exe:
        if logger:
            logger.warning("AI専用ウィンドウ用の Chrome / Edge が見つかりません。")
        return False

    profile_dir = get_ai_window_profile_dir(app_dir)
    cmd = [
        exe,
        f"--user-data-dir={profile_dir}",
        f"--remote-debugging-port={port}",
        "--no-first-run",
        "--no-default-browser-check",
        "--window-position=40,40",
        "--window-size=1120,820",
    ]
    if initial_url:
        cmd.append(initial_url)

    creationflags = 0
    if sys.platform == "win32":
        creationflags = (
            getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
            | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
        )
    try:
        subprocess.Popen(
            cmd,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            close_fds=True,
            creationflags=creationflags,
        )
        for _ in range(20):
            if is_ai_window_alive(port):
                if logger:
                    logger.info(f"🤖 AI専用固定ウィンドウを起動しました (CDP port {port})")
                return True
            time.sleep(0.4)
    except Exception as e:
        if logger:
            logger.warning(f"AI専用固定ウィンドウ起動エラー: {e}")
    return is_ai_window_alive(port)


def close_fixed_ai_chrome_window(app_dir: str | None = None, port: int = AI_WINDOW_CDP_PORT, kill_by_ps: bool = True) -> None:
    """AI専用固定Chromeウィンドウ (_AI_DEDICATED_WINDOW) を高速・確実に終了しロック残骸を掃除する"""
    if is_ai_window_alive(port):
        try:
            opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            with opener.open(f"http://127.0.0.1:{int(port)}/json/list", timeout=0.6) as resp:
                targets = json.loads(resp.read().decode("utf-8", errors="replace"))
            if isinstance(targets, list):
                for t in targets[:10]:
                    tid = t.get("id")
                    if tid:
                        try:
                            with opener.open(f"http://127.0.0.1:{int(port)}/json/close/{tid}", timeout=0.4):
                                pass
                        except Exception:
                            pass
        except Exception:
            pass

    profile_dir = get_ai_window_profile_dir(app_dir)
    if kill_by_ps and sys.platform == "win32":
        try:
            escaped = os.path.abspath(profile_dir).replace("'", "''")
            port_flag = f"--remote-debugging-port={int(port)}"
            ps_cmd = (
                "$targets = Get-CimInstance Win32_Process | Where-Object { "
                "($_.Name -eq 'chrome.exe' -or $_.Name -eq 'msedge.exe' -or $_.Name -eq 'chromium.exe' -or $_.Name -eq 'chrome_launcher.exe') -and "
                f"($_.CommandLine -like '*{escaped}*' -or $_.CommandLine -like '*{AI_WINDOW_PROFILE_NAME}*' -or $_.CommandLine -like '*{port_flag}*') "
                "}; "
                "foreach ($p in $targets) { "
                "  & taskkill /PID $p.ProcessId /T /F 2>$null | Out-Null; "
                "  Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue "
                "}"
            )
            subprocess.run(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_cmd],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=6,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except Exception:
            pass

    for lock_name in ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"):
        lp = os.path.join(profile_dir, lock_name)
        if os.path.exists(lp) or os.path.islink(lp):
            try:
                os.remove(lp)
            except Exception:
                pass


def parse_api_key_and_url(raw_val: str) -> tuple[str, str]:
    """
    'AI APIキー / 接続URL' 欄から APIキー と 接続URL を分離する。
      - http://... / https://... のみ -> ("", url)
      - key|https://... または url|key -> 両方対応
      - それ以外 -> (key, "")
    """
    s = str(raw_val or "").strip()
    if not s:
        return "", ""
    if "|" in s:
        parts = [p.strip() for p in s.split("|", 1)]
        if parts[0].startswith(("http://", "https://")):
            return parts[1], parts[0]
        return parts[0], parts[1]
    if s.startswith(("http://", "https://")):
        return "", s
    return s, ""


def _resolve_api_key(engine: str, explicit_key: str) -> str:
    if explicit_key:
        return explicit_key
    for env_name in ENV_KEY_MAP.get(engine, []):
        val = os.environ.get(env_name, "").strip()
        if val:
            return val
    return ""


def _http_post_json(url: str, payload: dict, headers: dict | None = None, timeout: int = 45) -> dict:
    body = json.dumps(payload).encode("utf-8")
    req_headers = {
        "Content-Type": "application/json",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    }
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, data=body, headers=req_headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            return json.loads(raw)
    except urllib.error.HTTPError as he:
        err_body = he.read().decode("utf-8", errors="replace")[:300]
        raise RuntimeError(f"HTTP {he.code}: {err_body}") from he


def _http_get_json(url: str, timeout: int = 8) -> dict:
    req = urllib.request.Request(url, headers={"User-Agent": "XAutoPost-AI/1.0"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def load_ai_history(app_dir: str | None = None) -> dict:
    p = os.path.join(app_dir or get_app_dir(), "ai_post_history.json")
    if not os.path.exists(p):
        return {}
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_ai_history_entry(clean_id: str, text: str, engine: str, app_dir: str | None = None) -> None:
    p = os.path.join(app_dir or get_app_dir(), "ai_post_history.json")
    hist = load_ai_history(app_dir)
    arr = hist.get(clean_id, [])
    if not isinstance(arr, list):
        arr = []
    arr.append({
        "text": text,
        "engine": engine,
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    })
    hist[clean_id] = arr[-20:]
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(hist, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


AI_SKIP_DB_FILE = "ai_skip_history.json"


def load_ai_skip_db(app_dir: str | None = None) -> dict:
    p = os.path.join(app_dir or get_app_dir(), AI_SKIP_DB_FILE)
    if not os.path.exists(p):
        return {}
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_ai_skip_db_entry(
    clean_id: str,
    reason: str,
    engine: str = "",
    sheet_name: str = "",
    theme_label: str = "",
    matched_ng_words: list[str] | None = None,
    output_preview: str = "",
    detail: str = "",
    app_dir: str | None = None,
) -> dict:
    p = os.path.join(app_dir or get_app_dir(), AI_SKIP_DB_FILE)
    db = load_ai_skip_db(app_dir)
    key = (clean_id or "default").strip() or "default"
    arr = db.get(key, [])
    if not isinstance(arr, list):
        arr = []
    entry = {
        "reason": str(reason or "skipped"),
        "engine": str(engine or ""),
        "sheet_name": str(sheet_name or ""),
        "theme": str(theme_label or ""),
        "matched_ng_words": list(matched_ng_words or []),
        "output_preview": str(output_preview or "")[:160],
        "detail": str(detail or "")[:240],
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    arr.append(entry)
    db[key] = arr[-100:]
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(db, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return entry


def get_skipped_themes_set(
    clean_id: str,
    sheet_name: str = "",
    app_dir: str | None = None,
) -> set[str]:
    """
    ai_skip_history.json から、対象アカウント(clean_id)でスキップ登録済みの
    正規化テーマラベル集合を返す。sheet_name 指定時は該当シート(または空シート)を優先する。
    """
    db = load_ai_skip_db(app_dir)
    key = (clean_id or "default").strip() or "default"
    arr = db.get(key, [])
    if not isinstance(arr, list):
        return set()
    target_sheet = unicodedata.normalize("NFKC", str(sheet_name or "")).strip().lower()
    out: set[str] = set()
    for it in arr:
        if not isinstance(it, dict):
            continue
        it_sheet = unicodedata.normalize("NFKC", str(it.get("sheet_name") or "")).strip().lower()
        if target_sheet and it_sheet and it_sheet != target_sheet:
            continue
        th = unicodedata.normalize("NFKC", str(it.get("theme") or "")).strip().lower()
        th = re.sub(r"\s+", " ", th)
        if th:
            out.add(th)
    return out


def parse_ng_words(raw_ng_words: str) -> list[str]:
    if not raw_ng_words:
        return []
    out: list[str] = []
    seen: set[str] = set()
    for part in re.split(r"[,、;；\r\n]+", str(raw_ng_words)):
        tok = part.strip()
        if not tok:
            continue
        key = unicodedata.normalize("NFKC", tok).lower()
        if key not in seen:
            seen.add(key)
            out.append(tok)
    return out


def find_ng_words_in_text(text: str, raw_ng_words: str) -> list[str]:
    words = parse_ng_words(raw_ng_words)
    if not words:
        return []
    norm_text = unicodedata.normalize("NFKC", str(text or "")).lower()
    if not norm_text:
        return []
    matched: list[str] = []
    for w in words:
        norm_w = unicodedata.normalize("NFKC", w).lower()
        if norm_w and norm_w in norm_text:
            matched.append(w)
    return matched


def _get_open_ai_window_urls(port: int = AI_WINDOW_CDP_PORT) -> list[str]:
    try:
        with socket.create_connection(("127.0.0.1", int(port)), timeout=0.25):
            pass
    except Exception:
        return []
    try:
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with opener.open(f"http://127.0.0.1:{int(port)}/json/list", timeout=0.5) as resp:
            targets = json.loads(resp.read().decode("utf-8", errors="replace"))
        if not isinstance(targets, list):
            return []
        urls: list[str] = []
        for t in targets:
            if not isinstance(t, dict):
                continue
            if t.get("type", "page") != "page":
                continue
            u = str(t.get("url") or "").strip().lower()
            if u and u not in ("about:blank", "chrome://newtab/", "edge://newtab/"):
                urls.append(u)
        return urls
    except Exception:
        return []


def _is_engine_tab_open(engine: str, open_urls: list[str]) -> bool:
    if not open_urls:
        return False
    domains = ENGINE_TAB_DOMAINS.get(engine, ())
    if not domains and engine in WEB_CHAT_URLS:
        host = WEB_CHAT_URLS[engine].split("//")[-1].split("/")[0].lower()
        if host and host != "about:blank":
            domains = (host,)
    return any(dom in u for u in open_urls for dom in domains if dom)


def _is_local_llm_running(engine: str, custom_url: str = "") -> bool:
    eng = engine.strip().lower()
    if eng == "ollama":
        base = (custom_url or "http://127.0.0.1:11434").rstrip("/")
        probe_url = base if base.endswith("/api/tags") else f"{base}/api/tags"
        default_host, default_port = "127.0.0.1", 11434
    elif eng == "lmstudio":
        base = (custom_url or "http://127.0.0.1:1234/v1").rstrip("/")
        probe_url = base if base.endswith("/models") else f"{base}/models"
        default_host, default_port = "127.0.0.1", 1234
    else:
        return False

    try:
        parsed = urllib.parse.urlparse(probe_url)
        host = parsed.hostname or default_host
        port = parsed.port or (443 if parsed.scheme == "https" else default_port)
        with socket.create_connection((host, int(port)), timeout=0.3):
            pass
    except Exception:
        return False
    try:
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with opener.open(probe_url, timeout=0.5) as resp:
            return 200 <= resp.status < 400
    except Exception:
        return False


FIXED_AI_SYSTEM_PROMPT = ""


DEFAULT_SAMPLE_ROW_PROMPTS = {
    "読者の共感を呼ぶ自然なxポストを1件作成してください。",
    "読者の共感を呼ぶ自然なxポストを1件作成してください",
}


def is_default_row_prompt(text: str) -> bool:
    s = unicodedata.normalize("NFKC", str(text or "")).strip().lower()
    return s in DEFAULT_SAMPLE_ROW_PROMPTS


def is_explicit_theme_row(text: str) -> bool:
    s = str(text or "")
    return ("【今回の発信テーマ】" in s) or ("【今回の切り口・トピック】" in s)


def _fallback_extract_theme_entries(text: str) -> list[dict]:
    """update_themes_excel が使えない環境向けの簡易テーマ抽出フォールバック"""
    src = str(text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not src:
        return []
    lines = src.split("\n")
    cats: list[dict] = []
    cur: dict | None = None
    h_alpha = re.compile(r"^(?:#{2,4}\s*)?([A-Za-z][\.．:：\)\]、]\s*\S.+)$")
    h_alpha_jp = re.compile(r"^([A-Z])\s+([^\x00-\x7F].*)$")
    h_brk = re.compile(r"^(?:【([^】]+)】|\[([^\]]+)\])$")
    h_sym = re.compile(r"^[■□◆◇▼●◎★☆①-⑳]\s*(.+)$")
    bul = re.compile(r"^\s*(?:[-*・•▪▫◦]|(\d+)[\.．\)])\s*(.+)$")
    for ln in lines:
        raw = ln.strip()
        if not raw:
            continue
        st = unicodedata.normalize("NFKC", raw)
        ma = h_alpha.match(st)
        maj = h_alpha_jp.match(st)
        mb = h_brk.match(st)
        ms = h_sym.match(st)
        mbu = bul.match(unicodedata.normalize("NFKC", ln))
        if ma and not mbu:
            raw_h = re.sub(r"^#{2,4}\s*", "", ma.group(1)).strip()
            letter = raw_h[0].upper() if raw_h else chr(ord("A") + (len(cats) % 26))
            t = re.sub(r"^[A-Za-z][\.．:：\)\]、]\s*", "", raw_h).strip()
            cur = {"title": t, "slot_letter": letter, "items": []}
            cats.append(cur)
        elif maj and not mbu:
            cur = {"title": maj.group(2).strip(), "slot_letter": maj.group(1).upper(), "items": []}
            cats.append(cur)
        elif mb and not mbu:
            inner = (mb.group(1) or mb.group(2) or "").strip()
            if inner not in ("今回の発信テーマ", "今回の切り口・トピック"):
                cur = {"title": inner, "slot_letter": chr(ord("A") + (len(cats) % 26)), "items": []}
                cats.append(cur)
        elif ms and not mbu:
            cur = {"title": ms.group(1).strip(), "slot_letter": chr(ord("A") + (len(cats) % 26)), "items": []}
            cats.append(cur)
        elif mbu and cur is not None:
            v = mbu.group(2).strip()
            if v:
                cur["items"].append(v)
        elif cur is not None and not st.startswith("#"):
            cur["items"].append(raw)
    if cats:
        max_len = max((len(c["items"]) for c in cats), default=0)
        if max_len == 0:
            if len(cats) >= 2:
                return [{"slot": c["slot_letter"], "category": c["title"], "topic": "", "text": f"【今回の発信テーマ】\n{c['title']}"} for c in cats]
            return []
        out = []
        for r in range(max_len):
            for c in cats:
                if r < len(c["items"]):
                    topic_t = c["items"][r]
                    out.append({
                        "slot": f"{c['slot_letter']}{r + 1}",
                        "category": c["title"],
                        "topic": topic_t,
                        "text": f"【今回の発信テーマ】{c['title']}\n【今回の切り口・トピック】{topic_t}",
                    })
        return out if len(out) >= 2 else []
    bullets = []
    for ln in lines:
        mbu = bul.match(unicodedata.normalize("NFKC", ln))
        if mbu and mbu.group(2).strip():
            bullets.append(mbu.group(2).strip())
    if len(bullets) >= 2:
        return [{"slot": f"#{i + 1}", "category": b, "topic": "", "text": f"【今回の発信テーマ】\n{b}"} for i, b in enumerate(bullets)]
    return []


def _fallback_extract_theme_candidates(text: str) -> list[str]:
    return [e["text"] for e in _fallback_extract_theme_entries(text)]


def extract_theme_entries(raw_text: str) -> list[dict]:
    """
    テーマ欄・条件欄に複数テーマ一覧が記述されている場合、
    [{"slot": "A1", "category": "...", "topic": "...", "text": "..."}, ...] を返す。
    """
    src = str(raw_text or "").strip()
    if not src:
        return []
    try:
        import update_themes_excel as _ute
        if hasattr(_ute, "parse_interleaved_themes_with_slots"):
            _, entries = _ute.parse_interleaved_themes_with_slots(src)
            return entries if len(entries) >= 2 else []
        _, items = _ute.parse_interleaved_themes_text(src)
        if len(items) >= 2:
            return [{"slot": f"#{i + 1}", "category": "", "topic": "", "text": it} for i, it in enumerate(items)]
        return []
    except Exception:
        entries = _fallback_extract_theme_entries(src)
        return entries if len(entries) >= 2 else []


def extract_theme_candidates(raw_text: str) -> list[str]:
    """
    テーマ欄・条件欄に複数テーマ一覧（A.〜F. / A.単体 / ### A. / 【】 / ■ / 1. カテゴリ / 箇条書き 等）が
    記述されている場合、交互順（または並び順）で展開された1件ごとの文字列リストを返す。
    単一テーマ文（1〜2行の通常文章など）の場合は [] を返す。
    """
    return [e["text"] for e in extract_theme_entries(raw_text)]


def get_theme_slot_label(raw_text: str, zero_based_index: int) -> str:
    entries = extract_theme_entries(raw_text)
    if 0 <= zero_based_index < len(entries):
        return str(entries[zero_based_index].get("slot") or "")
    return ""


def _looks_like_multi_theme_list(text: str) -> bool:
    return bool(extract_theme_candidates(text))


def _load_theme_state(app_dir: str | None = None) -> dict:
    p = os.path.join(app_dir or get_app_dir(), "ai_theme_state.json")
    if not os.path.exists(p):
        return {}
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_theme_state(state: dict, app_dir: str | None = None) -> None:
    p = os.path.join(app_dir or get_app_dir(), "ai_theme_state.json")
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def format_theme_item_summary(item_text: str) -> str:
    raw = str(item_text or "").strip()
    if not raw:
        return ""
    m_t = re.search(r"【今回の発信テーマ】\s*(.+)", raw)
    m_k = re.search(r"【今回の切り口・トピック】\s*(.+)", raw)
    if m_t and m_k:
        return f"{m_k.group(1).strip()}（{m_t.group(1).strip()}）"
    if m_k:
        return m_k.group(1).strip()
    if m_t:
        return m_t.group(1).strip()
    return " ／ ".join(ln.strip() for ln in raw.splitlines() if ln.strip())[:70]


def get_next_ai_theme_from_box(
    raw_theme_text: str,
    state_key: str = "default",
    app_dir: str | None = None,
    advance: bool = False,
    excluded_themes: set[str] | None = None,
) -> tuple[str, int, int, str]:
    """
    テーマ入力欄の複数テーマ一覧から今回使う1件を順番（交互順）に返す。
    excluded_themes が指定された場合はスキップDB登録済みテーマを除外する。
    戻り値: (selected_item, current_1based_index, total_count, next_item)
    """
    all_items = extract_theme_candidates(raw_theme_text)
    if not all_items:
        return "", 0, 0, ""

    if excluded_themes:
        norm_excl = {
            re.sub(r"\s+", " ", unicodedata.normalize("NFKC", str(x or "")).strip().lower())
            for x in excluded_themes
            if str(x or "").strip()
        }
        items = [
            it
            for it in all_items
            if (
                re.sub(r"\s+", " ", unicodedata.normalize("NFKC", it).strip().lower()) not in norm_excl
                and re.sub(r"\s+", " ", unicodedata.normalize("NFKC", format_theme_item_summary(it)).strip().lower()) not in norm_excl
            )
        ]
        if not items:
            return "", 0, len(all_items), ""
    else:
        items = all_items

    total = len(items)
    sig = hashlib.sha256("\n".join(items).encode("utf-8")).hexdigest()
    state = _load_theme_state(app_dir)
    entry = state.get(state_key) if isinstance(state.get(state_key), dict) else {}
    if entry.get("sig") == sig:
        try:
            idx = int(entry.get("idx", 0)) % total
        except Exception:
            idx = 0
    else:
        idx = 0

    selected = items[idx]
    nxt_idx = (idx + 1) % total
    next_item = items[nxt_idx]

    if advance:
        state[state_key] = {
            "idx": nxt_idx,
            "sig": sig,
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        _save_theme_state(state, app_dir)

    return selected, idx + 1, total, next_item


def advance_ai_theme_from_box(
    raw_theme_text: str,
    state_key: str = "default",
    app_dir: str | None = None,
    excluded_themes: set[str] | None = None,
) -> str:
    """投稿成功後などにテーマ欄ローテーションの順番を1つ次へ進める。"""
    selected, _, _, _ = get_next_ai_theme_from_box(
        raw_theme_text,
        state_key=state_key,
        app_dir=app_dir,
        advance=True,
        excluded_themes=excluded_themes,
    )
    return selected


def parse_ai_hashtags(raw_hashtags: str) -> list[str]:
    """
    登録されたハッシュタグ設定（例: "#〇〇,#○○" / "〇〇,○○" / "＃〇〇、＃○○"）を解析し、
    常に半角 '#' 付きの重複なしリストとして順番通りに返す。
    """
    s = str(raw_hashtags or "").strip()
    if not s:
        return []
    tokens = re.split(r"[,，、\r\n]+|\s+(?=[#＃])", s)
    tags: list[str] = []
    seen: set[str] = set()
    for tok in tokens:
        t = tok.strip()
        if not t:
            continue
        core = re.sub(r"^[#＃\s]+", "", t).strip()
        core = re.sub(r"\s+", "", core)
        if not core:
            continue
        tag = f"#{core}"
        if tag not in seen:
            seen.add(tag)
            tags.append(tag)
    return tags


def _load_hashtag_state(app_dir: str | None = None) -> dict:
    p = os.path.join(app_dir or get_app_dir(), "ai_hashtag_state.json")
    if not os.path.exists(p):
        return {}
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_hashtag_state(state: dict, app_dir: str | None = None) -> None:
    p = os.path.join(app_dir or get_app_dir(), "ai_hashtag_state.json")
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def get_next_ai_hashtag(
    raw_hashtags: str,
    state_key: str = "default",
    app_dir: str | None = None,
    advance: bool = False,
) -> tuple[str, int, int, str]:
    """
    登録ハッシュタグ一覧から今回使う半角 '#キーワード' を順番に返す。
    戻り値: (selected_tag, current_1based_index, total_count, next_tag)
    """
    tags = parse_ai_hashtags(raw_hashtags)
    if not tags:
        return "", 0, 0, ""
    total = len(tags)
    sig = "|".join(tags)
    state = _load_hashtag_state(app_dir)
    entry = state.get(state_key) if isinstance(state.get(state_key), dict) else {}
    if entry.get("sig") == sig:
        try:
            idx = int(entry.get("idx", 0)) % total
        except Exception:
            idx = 0
    else:
        idx = 0

    selected = tags[idx]
    nxt_idx = (idx + 1) % total
    next_tag = tags[nxt_idx]

    if advance:
        state[state_key] = {
            "idx": nxt_idx,
            "sig": sig,
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        _save_hashtag_state(state, app_dir)

    return selected, idx + 1, total, next_tag


def advance_ai_hashtag(
    raw_hashtags: str,
    state_key: str = "default",
    app_dir: str | None = None,
) -> str:
    """投稿成功後などにハッシュタグの順番を1つ次へ進める。"""
    selected, _, _, _ = get_next_ai_hashtag(
        raw_hashtags, state_key=state_key, app_dir=app_dir, advance=True
    )
    return selected


def apply_hashtag_to_post(text: str, hashtag: str) -> str:
    """
    AIが生成した投稿文に、指定の半角 '#登録キーワード' を重複なく確実に付与する。
    ・本文内に全角 '＃キーワード' が含まれていれば半角 '#キーワード' に統一する
    ・まだ本文に含まれていなければ末尾に改行して '#キーワード' を付与する
    """
    body = str(text or "").strip()
    tag = str(hashtag or "").strip()
    if not body or not tag:
        return body
    core = re.sub(r"^[#＃\s]+", "", tag).strip()
    core = re.sub(r"\s+", "", core)
    if not core:
        return body
    half_tag = f"#{core}"

    pat = re.compile(
        r"(^|[\s\u3000])([#＃]" + re.escape(core) + r")(?=$|[\s\u3000、。,.!?！？])"
    )
    if pat.search(body):
        return pat.sub(lambda m: f"{m.group(1)}{half_tag}", body).strip()

    return f"{body.rstrip()}\n{half_tag}"


def build_tweet_generation_prompts(
    prompt_instruction: str = "",
    ai_settings: dict | None = None,
    memo: str = "",
    selected_hashtag: str = "",
    selected_theme_item: str = "",
) -> tuple[str, str]:
    """
    Excel構成「導入文」〜「出力ルール」の14項目を上から順番通りに「# 項目名」形式で組み立てて返す。
    ・空欄の項目（導入文を含む）はAIへ送信しない。
    ・【投稿テーマ（切り口）】や【今回のポスト条件・依頼内容】に複数テーマ一覧が入っている場合や
      行展開テーマが選ばれた場合は、一覧全体や未編集のサンプル例文ではなく
      「その順番で選ばれた1件のテーマ・切り口」だけを # 投稿テーマ（切り口） / # 今回のポスト条件・依頼内容 として送信する。
    """
    st = ai_settings or {}

    base_prompt = str(st.get("ai_main_prompt") or "").strip()
    raw_post_theme = str(st.get("ai_post_theme") or "").strip()
    raw_post_conditions = str(st.get("ai_post_conditions") or "").strip()
    row_prompt = str(prompt_instruction or "").strip()

    old_placeholder = "毎回あわせて指定される【今回の発信テーマ】および【今回の切り口・トピック】1つのみに沿って投稿を1件作成してください。"
    old_placeholder_2 = "今回 # 07 / # 08 で指定された1つのテーマおよび切り口のみに沿って投稿を1件作成してください。"
    old_placeholder_3 = "今回 # 06 / # 09 で指定された1つのテーマおよび条件のみに沿って投稿を1件作成してください。"
    new_placeholder = "今回 # 投稿テーマ（切り口） / # 今回のポスト条件・依頼内容 で指定された1つのテーマおよび条件のみに沿って投稿を1件作成してください。"

    is_theme_row = is_explicit_theme_row(row_prompt)
    row_is_default = is_default_row_prompt(row_prompt)
    theme_candidates = extract_theme_candidates(raw_post_theme)
    cond_candidates = extract_theme_candidates(raw_post_conditions)
    has_multi_theme_box = len(theme_candidates) >= 2
    has_multi_cond_box = len(cond_candidates) >= 2

    def _split_theme_and_topic(txt: str) -> tuple[str, str]:
        tag_t = "【今回の発信テーマ】"
        tag_k = "【今回の切り口・トピック】"
        idx_t = txt.find(tag_t)
        idx_k = txt.find(tag_k)
        if idx_t >= 0 and idx_k >= 0:
            if idx_t < idx_k:
                return txt[idx_t + len(tag_t):idx_k].strip(), txt[idx_k + len(tag_k):].strip()
            return txt[idx_t + len(tag_t):].strip(), txt[idx_k + len(tag_k):idx_t].strip()
        if idx_t >= 0:
            return txt[idx_t + len(tag_t):].strip(), ""
        if idx_k >= 0:
            return "", txt[idx_k + len(tag_k):].strip()
        return txt.strip(), ""

    def _replace_known_placeholders(src: str, repl: str) -> str:
        for ph in (old_placeholder, old_placeholder_2, old_placeholder_3, new_placeholder):
            if ph in src:
                return src.replace(ph, repl, 1)
        return src

    def _merge_main_and_custom_row(base: str, row: str, is_def: bool) -> str:
        if not base:
            return row
        replaced_base = _replace_known_placeholders(base, new_placeholder)
        if not row or is_def or row == base:
            return replaced_base
        ph_replaced = _replace_known_placeholders(base, row)
        if ph_replaced != base:
            return ph_replaced
        return f"{replaced_base}\n\n{row}"

    post_conditions_for_ai = "" if has_multi_cond_box else raw_post_conditions

    if is_theme_row:
        sel_cat, sel_topic = _split_theme_and_topic(row_prompt)
        if sel_topic and sel_cat:
            post_theme_for_ai = f"{sel_topic}（テーマ分類: {sel_cat}）"
        else:
            post_theme_for_ai = sel_topic or sel_cat or row_prompt
        combined_prompt = _replace_known_placeholders(base_prompt, new_placeholder) if base_prompt else ""
    elif has_multi_theme_box:
        picked = str(selected_theme_item or "").strip() or theme_candidates[0]
        sel_cat, sel_topic = _split_theme_and_topic(picked)
        if sel_topic and sel_cat:
            post_theme_for_ai = f"{sel_topic}（テーマ分類: {sel_cat}）"
        else:
            post_theme_for_ai = sel_topic or sel_cat or picked
        combined_prompt = _merge_main_and_custom_row(base_prompt, row_prompt, row_is_default)
    elif has_multi_cond_box:
        post_theme_for_ai = raw_post_theme
        picked = str(selected_theme_item or "").strip() or cond_candidates[0]
        sel_cat, sel_topic = _split_theme_and_topic(picked)
        if sel_cat and sel_topic:
            post_conditions_for_ai = f"{sel_cat}\n{sel_topic}"
        else:
            post_conditions_for_ai = sel_cat or sel_topic or picked
        combined_prompt = _merge_main_and_custom_row(base_prompt, row_prompt, row_is_default)
    else:
        post_theme_for_ai = raw_post_theme
        if base_prompt and row_prompt and not row_is_default and row_prompt != base_prompt:
            replaced = _replace_known_placeholders(base_prompt, row_prompt)
            if replaced != base_prompt:
                combined_prompt = replaced
            else:
                combined_prompt = f"{base_prompt}\n\n{row_prompt}"
        else:
            combined_prompt = base_prompt or row_prompt

    # 互換: もし旧設定辞書が直接渡された場合も漏れなく反映
    intro_val = str(st.get("ai_intro") or "").strip()
    role_val = str(st.get("ai_role") or st.get("ai_role_purpose") or "").strip()
    knowledge_val = str(st.get("ai_knowledge") or "").strip()
    legacy_usp = str(st.get("ai_usp") or "").strip()
    if legacy_usp and legacy_usp not in knowledge_val:
        knowledge_val = f"{knowledge_val}\n\n{legacy_usp}".strip() if knowledge_val else legacy_usp
    legacy_angle = str(st.get("ai_post_angle") or "").strip()
    if legacy_angle and legacy_angle not in post_conditions_for_ai:
        post_conditions_for_ai = f"{post_conditions_for_ai}\n{legacy_angle}".strip() if post_conditions_for_ai else legacy_angle
    ng_val = str(st.get("ai_ng_rules") or "").strip()
    legacy_acc = str(st.get("ai_accuracy_rules") or "").strip()
    if legacy_acc and legacy_acc not in ng_val:
        ng_val = f"{ng_val}\n\n{legacy_acc}".strip() if ng_val else legacy_acc

    output_rules_val = str(st.get("ai_output_rules") or "").strip()
    main_prompt_val = combined_prompt.strip()
    tag_clean = ""
    if selected_hashtag:
        parsed_sel = parse_ai_hashtags(selected_hashtag)
        tag_clean = parsed_sel[0] if parsed_sel else ""
    if tag_clean:
        budget_note = (
            f"※投稿時に末尾へ半角「{tag_clean}」を自動付与するため、"
            f"その文字数も含めて140文字以内に収まるよう本文を作成してください（本文内への「{tag_clean}」の重複記載は不要です）。"
        )
        if output_rules_val:
            output_rules_val = f"{output_rules_val}\n{budget_note}"
        elif main_prompt_val:
            main_prompt_val = f"{main_prompt_val}\n{budget_note}"

    custom_rows = st.get("_custom_profile_rows")
    if isinstance(custom_rows, list) and custom_rows:
        ordered_fields = []
        replaced_theme_done = False
        replaced_cond_done = False
        replaced_main_done = False
        replaced_out_done = False
        for c_item in custom_rows:
            c_lbl = str(c_item.get("label") or "").strip()
            if not c_lbl:
                continue
            c_val = str(c_item.get("value") or "").strip()
            norm_c_lbl = unicodedata.normalize("NFKC", c_lbl).lstrip("#").strip()
            norm_no_num = re.sub(r"^\d+[\.．\s]*", "", norm_c_lbl).strip()
            if any(k in norm_no_num for k in ("投稿テーマ", "テーマ・カテゴリー")):
                c_val = post_theme_for_ai.strip()
                replaced_theme_done = True
            elif any(k in norm_no_num for k in ("今回のポスト条件", "依頼内容")):
                c_val = post_conditions_for_ai.strip()
                replaced_cond_done = True
            elif any(k in norm_no_num for k in ("ポスト作成指示", "投稿作成ルール", "プロンプト")):
                c_val = main_prompt_val
                replaced_main_done = True
            elif "出力ルール" in norm_no_num:
                c_val = output_rules_val
                replaced_out_done = True
            ordered_fields.append((c_lbl, c_val))
        if not replaced_theme_done and post_theme_for_ai.strip():
            ordered_fields.append(("投稿テーマ（切り口）", post_theme_for_ai.strip()))
        if not replaced_cond_done and post_conditions_for_ai.strip():
            ordered_fields.append(("今回のポスト条件・依頼内容", post_conditions_for_ai.strip()))
        if not replaced_main_done and main_prompt_val:
            ordered_fields.append(("ポスト作成指示", main_prompt_val))
        if not replaced_out_done and output_rules_val:
            ordered_fields.append(("出力ルール", output_rules_val))
    else:
        ordered_fields = [
            ("導入文", intro_val),
            ("あなたの役割", role_val),
            ("キャラ設定", str(st.get("ai_persona") or "").strip()),
            ("ターゲット層", str(st.get("ai_target_audience") or "").strip()),
            ("ポストの目的", str(st.get("ai_post_purpose") or "").strip()),
            ("アカウント知識DB", knowledge_val),
            ("投稿テーマ（切り口）", post_theme_for_ai.strip()),
            ("具体的なCTA（行動喚起）", str(st.get("ai_post_goal") or "").strip()),
            ("口調・文体ルール", str(st.get("ai_tone_rules") or "").strip()),
            ("今回のポスト条件・依頼内容", post_conditions_for_ai.strip()),
            ("ポスト作成指示", main_prompt_val),
            ("作成方針（自動選定）", str(st.get("ai_creation_policy") or "").strip()),
            ("NGルール", ng_val),
            ("出力ルール", output_rules_val),
        ]

    def _strip_redundant_heading(lbl: str, text: str) -> str:
        s = str(text or "").strip()
        if not s:
            return ""
        lines = s.splitlines()
        first_norm = re.sub(r"\s+", " ", unicodedata.normalize("NFKC", lines[0]).strip().lstrip("#").strip())
        lbl_norm = unicodedata.normalize("NFKC", lbl).strip()
        lbl_no_dot = re.sub(r"^(\d+)[\.．\s]+", r"\1 ", lbl_norm).strip()
        lbl_no_num = re.sub(r"^\d+[\.．\s]+", "", lbl_norm).strip()
        first_no_num = re.sub(r"^\d+[\.．\s]+", "", first_norm).strip()
        if first_norm in (lbl_norm, lbl_no_dot, lbl_no_num) or first_no_num == lbl_no_num:
            return "\n".join(lines[1:]).strip()
        return s

    user_blocks = []
    for label, val in ordered_fields:
        cleaned_val = _strip_redundant_heading(label, val)
        if cleaned_val:
            user_blocks.append(f"# {label}\n{cleaned_val}")
    if not user_blocks:
        fallback_only = str(st.get("memo") or memo or "").strip() or "自然なXのポストの本文を1件作成してください。"
        user_blocks = [f"# ポスト作成指示\n{fallback_only}"]

    return FIXED_AI_SYSTEM_PROMPT, "\n\n".join(user_blocks)


def _strip_matching_outer_quotes(txt: str) -> str:
    """全体が1組の括弧・引用符（「」『』""''）で囲まれている場合のみ外側を除去する"""
    pairs = [("「", "」"), ("『", "』"), ('"', '"'), ("'", "'"), ("“", "”")]
    s = txt.strip()
    for _ in range(2):
        changed = False
        for op, cl in pairs:
            if len(s) >= 2 and s.startswith(op) and s.endswith(cl):
                if op == cl:
                    inner = s[1:-1].strip()
                    if inner and op not in inner:
                        s = inner
                        changed = True
                        break
                else:
                    depth = 0
                    matched_at_end = True
                    for idx, ch in enumerate(s):
                        if ch == op:
                            depth += 1
                        elif ch == cl:
                            depth -= 1
                            if depth == 0 and idx < len(s) - 1:
                                matched_at_end = False
                                break
                    if matched_at_end and depth == 0:
                        inner = s[1:-1].strip()
                        if inner:
                            s = inner
                            changed = True
                            break
        if not changed:
            break
    return s


class AISkipError(RuntimeError):
    """ポリシー拒否・NG語句検出・生成不可などにより投稿をスキップすべき場合の例外"""
    def __init__(
        self,
        message: str,
        reason: str = "skipped",
        engine: str = "",
        matched_ng_words: list[str] | None = None,
        output_preview: str = "",
    ):
        super().__init__(message)
        self.reason = reason
        self.engine = engine
        self.matched_ng_words = list(matched_ng_words or [])
        self.output_preview = output_preview


class AIRefusalError(AISkipError):
    """AIが安全性・コンテンツポリシー等を理由に生成を拒否した場合の例外"""
    def __init__(self, message: str, engine: str = "", output_preview: str = ""):
        super().__init__(message, reason="policy_refusal", engine=engine, output_preview=output_preview)


class AINGWordError(AISkipError):
    """AIの出力文章にExcel登録済みのNG語句が含まれていた場合の例外"""
    def __init__(
        self,
        message: str,
        matched_ng_words: list[str] | None = None,
        engine: str = "",
        output_preview: str = "",
    ):
        super().__init__(
            message,
            reason="ng_word",
            engine=engine,
            matched_ng_words=matched_ng_words,
            output_preview=output_preview,
        )


def is_ai_refusal_response(text: str) -> bool:
    """AIが安全性・コンテンツポリシー等を理由に生成を拒否する定型文を返したか判定する"""
    s = re.sub(r"\s+", " ", str(text or "").strip())
    if not s:
        return False
    low = s.lower()

    jp_refusal_patterns = [
        r"(?:投稿文|ポスト|ツイート|文章|テキスト|コンテンツ|内容|メッセージ|ご依頼|リクエスト|ご要望|その(?:ような|種の)|この(?:ような|種の)|これ|それ).{0,35}(?:作成|生成|お手伝い|提供|対応|出力|提案|記述|書くこと|お応え|お答え|応え).{0,15}(?:できません|いたしかねます|お受けできません|できませんでした|控えさせていただ|ご遠慮)",
        r"(?:申し訳|すみません|恐れ入り|誠に|あいにく|残念(?:ながら)?).{0,45}(?:作成|生成|お手伝い|提供|対応|出力|お答え|お応え|応え|お受け).{0,15}(?:できません|いたしかねます)",
        r"(?:性的|成人向け|アダルト|違法|危険|有害|暴力|規約|ポリシー|ガイドライン|安全面|コンプライアンス|モラル|法律|法令|倫理).{0,35}(?:ため|理由|観点から|により|に反|に抵触|できません|お答えできません|お応えできません|作成できません|お手伝いできません|お断り)",
        r"(?:投稿文|ポスト|ツイート|文章|ご依頼|ご要望|リクエスト)は(?:作成|生成|お受け|対応)(?:でき|いたしかね)ます",
        r"(?:お手伝い|対応|作成|生成|お答え|お応え)(?:することが|は)?できません[。！!]?(?:\s|$)",
        r"(?:ガイドライン|利用規約|ポリシー)に(?:反する|違反する|抵触する)",
    ]
    for pat in jp_refusal_patterns:
        if re.search(pat, s):
            return True

    en_refusal_patterns = [
        r"^(?:i'?m\s+sorry|sorry|i\s+apologize|unfortunately)[,.\s]+.*?(?:cannot|can't|unable|not\s+able|won't|will\s+not|refuse)",
        r"\bi\s+(?:cannot|can't|won't|will\s+not|am\s+unable\s+to|am\s+not\s+able\s+to)\s+(?:create|generate|write|produce|help|assist|fulfill|provide|draft)\b",
        r"\b(?:against|violates?)\s+(?:my|our|the)?\s*(?:safety|content|usage|ethical)?\s*(?:policy|policies|guidelines|rules|principles)\b",
        r"\bas\s+an\s+ai(?:\s+language\s+model)?[,.\s]+i\s+(?:cannot|can't|am\s+unable)\b",
    ]
    for pat in en_refusal_patterns:
        if re.search(pat, low):
            return True

    return False


def _strip_inline_speaker_and_model_prefix(text: str) -> str:
    """行頭で改行なしに連結された発言者ラベル・モデル名・下書きカードヘッダー（例: 'Duck.aiの発言GPT-6 Luna...', '下書きコピー...'）を除去する"""
    s = str(text or "").lstrip()
    speaker_re = re.compile(
        r"^(?:Duck\.ai|ChatGPT|Gemini|Claude|Grok|Perplexity|Copilot|DeepSeek|Qwen|Mistral|Mixtral|Venice|TalkAI|DeepAI|Llama|AI|Assistant|Bot|アシスタント)(?:の発言[:：]?|\s+said[:：]?)\s*",
        flags=re.IGNORECASE,
    )
    model_re = re.compile(
        r"^(?:"
        r"GPT-[0-9a-zA-Z._-]+(?:\s+(?:Luna|mini|nano|pro|turbo|omni|flash|preview|[0-9a-zA-Z._-]+))?"
        r"|Claude\s+[0-9]+(?:\.[0-9]+)?(?:\s+(?:Haiku|Sonnet|Opus|latest))*"
        r"|Llama\s+[0-9.]+(?:\s+[0-9]+[Bb])?(?:\s+Instruct)?"
        r"|Gemini\s+[0-9.]+(?:\s+(?:Flash|Pro|Ultra|Thinking))*"
        r"|o[134](?:-mini|-pro)?"
        r")(?![はがをにでとのもって、,])\s*",
        flags=re.IGNORECASE,
    )
    card_header_re = re.compile(
        r"^(?:"
        r"(?:下書き|ドラフト|draft|plaintext|plain\s*text|text|markdown|md|投稿文?|ポスト文?)\s*(?:コードをコピー|コピー|copy\s*code|copy)"
        r"|(?:コードをコピー|copy\s*code)"
        r"|下書き[:：\n]"
        r")\s*",
        flags=re.IGNORECASE,
    )
    thinking_header_re = re.compile(
        r"^(?:"
        r"\d+(?:\.\d+)?\s*(?:秒|s|ms|分|m)\s*(?:かかりました|考えました|思考しました|推論しました)(?:\s*[·・•|/]\s*\d+\s*(?:ステップ|steps?|件))?(?:\s*[>›»])?"
        r"|(?:thought|reasoned|worked|thinking)\s+for\s+\d+(?:\.\d+)?\s*(?:s|sec(?:onds?)?|m|min(?:utes?)?)(?:\s*[·・•|/]\s*\d+\s*steps?)?(?:\s*[>›»])?"
        r"|\d+(?:\.\d+)?s\s*[·・•|/]\s*\d+\s*steps?(?:\s*[>›»])?"
        r")\s*",
        flags=re.IGNORECASE,
    )
    for _ in range(5):
        prev = s
        s = speaker_re.sub("", s, count=1).lstrip()
        s = model_re.sub("", s, count=1).lstrip()
        s = card_header_re.sub("", s, count=1).lstrip()
        s = thinking_header_re.sub("", s, count=1).lstrip()
        if s == prev:
            break
    return s


_CITATION_DOMAIN_BADGE_RE = re.compile(
    r"[（(]\s*(?:[a-zA-Z0-9-]+\.)+(?:com|jp|net|org|co\.jp|ne\.jp|or\.jp|go\.jp|ac\.jp|lg\.jp|io|ai|me|tv|news|info|biz|dev|app|site|xyz|online|edu|gov)(?:\s*\+\d+)?\s*[)）]",
    flags=re.IGNORECASE,
)
_BARE_URL_RE = re.compile(
    r"(?:https?://|www\.)[^\s\u3000<>\"'」』)）\]。、！？]+",
    flags=re.IGNORECASE,
)
_MARKDOWN_LINK_RE = re.compile(r"\[([^\[\]]*)\]\(\s*(?:https?://|www\.)[^)\s]+\s*\)", flags=re.IGNORECASE)
_SOURCE_TAIL_HEADER_RE = re.compile(
    r"^(?:【?(?:出典|参考(?:文献|リンク|URL|サイト|元|情報)?|参照(?:元|リンク|URL)?|引用元|ソース|情報源|Sources?|References?|Citations?|Links?)】?)\s*[:：]?\s*$",
    flags=re.IGNORECASE,
)
_INLINE_SOURCE_PREFIX_RE = re.compile(
    r"^(?:出典|参考(?:文献|リンク|URL|サイト|元)?|参照(?:元|リンク|URL)?|引用元|ソース|Sources?|References?)[:：]\s*(?:https?://|www\.|\[).*$",
    flags=re.IGNORECASE,
)


def _strip_urls_and_citations(text: str) -> str:
    """AI検索結果等に含まれるURL・Markdownリンク・出典表記・参照バッジをポスト本文から除去する"""
    s = str(text or "")
    if not s:
        return ""

    def _replace_md_link(m: re.Match) -> str:
        anchor = (m.group(1) or "").strip()
        low_a = anchor.lower()
        # 引用番号・URL自体・ドメイン名・「出典/リンク」ラベルだけのリンクはアンカーごと除去
        if (
            not anchor
            or re.fullmatch(r"[\^#\[\]\d\s,.-]+", anchor)
            or _BARE_URL_RE.search(anchor)
            or re.fullmatch(
                r"(?:[a-z0-9-]+\.)+(?:com|jp|net|org|co\.jp|ne\.jp|or\.jp|go\.jp|ac\.jp|lg\.jp|io|ai|me|tv|news|info|biz|dev|app|site|xyz|online)(?:\s*\+\d+)?",
                low_a,
            )
            or low_a in ("source", "link", "url", "出典", "参考", "参照", "ソース", "リンク", "詳細", "こちら")
        ):
            return ""
        return anchor

    # 1. Markdownリンク [label](https://...) の URL 除去
    s = _MARKDOWN_LINK_RE.sub(_replace_md_link, s)

    # 2. 検索AIが付与する末尾の「出典:」「Sources:」セクション全体を切り落とす
    raw_lines = s.splitlines()
    for idx in range(1, len(raw_lines)):
        st_ln = raw_lines[idx].strip()
        if _SOURCE_TAIL_HEADER_RE.match(st_ln):
            head_txt = "\n".join(raw_lines[:idx]).strip()
            if head_txt:
                raw_lines = raw_lines[:idx]
                break

    cleaned_lines: list[str] = []
    for ln in raw_lines:
        cur = ln
        if _INLINE_SOURCE_PREFIX_RE.match(cur.strip()):
            continue
        had_leading_url = bool(re.match(r"^\s*(?:https?://|www\.|\[[^\]]*\]\((?:https?://|www\.))", ln, flags=re.IGNORECASE))
        had_url_at_end = bool(re.search(r"[:：]\s*(?:https?://|www\.)[^\s\u3000]+$", cur.strip(), flags=re.IGNORECASE))
        # ドメイン引用バッジ (example.com) や裸URLを除去
        cur = _CITATION_DOMAIN_BADGE_RE.sub("", cur)
        cur = _BARE_URL_RE.sub("", cur)
        # URL除去によって末尾に孤立した英字句読点・空括弧・末尾コロンを掃除
        cur = re.sub(r"(?:[（(]\s*[)）]|【\s*】|\[\s*\]|<\s*>)", "", cur)
        if had_url_at_end:
            cur = re.sub(r"[:：]\s*$", "", cur)
        if had_leading_url:
            cur = cur.lstrip()
        cur = re.sub(r"[ \t]{2,}", " ", cur)
        cur = re.sub(r"[ \t]+([。、！？])", r"\1", cur).rstrip()
        st_after = cur.strip()
        # 除去後に番号や中黒や空記号だけが残った行は捨てる（元々空行だった場合のみ改行として維持）
        if ln.strip() and (
            not st_after
            or re.fullmatch(r"(?:[-*・•▪▫◦_=|/:：、。.,]+|\[\d+\]|\d+[\.．\)])", st_after)
        ):
            continue
        cleaned_lines.append(cur)

    # 先頭・末尾の空行および3連続以上の空行を整理
    out = "\n".join(cleaned_lines)
    out = re.sub(r"\n{3,}", "\n\n", out)
    return out.strip()


def clean_generated_post(raw_text: str) -> str:
    txt = str(raw_text or "").strip()
    if not txt:
        return ""
    txt = _strip_inline_speaker_and_model_prefix(txt)
    # マークダウンコードブロック除去（先頭・末尾、および前置き後にコードブロックだけがある場合）
    fence_m = re.search(r"```[a-zA-Z0-9_-]*\s*\n([\s\S]+?)\n\s*```", txt)
    if fence_m:
        fenced_body = fence_m.group(1).strip()
        if fenced_body and len(fenced_body) >= 12:
            outside = (txt[:fence_m.start()] + txt[fence_m.end():]).strip()
            if not outside or len(outside) <= 120:
                txt = fenced_body
    txt = re.sub(r'^```[a-zA-Z0-9_-]*\s*', '', txt)
    txt = re.sub(r'\s*```$', '', txt).strip()

    prefixes = [
        r'^(?:以下[がは].{0,25}[：:]\s*)',
        r'^(?:X(?:投稿|ポスト)?案?[：:]\s*)',
        r'^(?:ツイート案?[：:]\s*)',
        r'^(?:投稿文?|ポスト文?|本文)[：:]\s*',
        r'^(?:案\s*[1１]?|パターン\s*[1１]?)[：:]\s*',
        r'^(?:Here\s+is\s+.*?:\s*)',
    ]
    for pat in prefixes:
        txt = re.sub(pat, '', txt, flags=re.IGNORECASE | re.MULTILINE).strip()

    # URL・出典リンク除去
    txt = _strip_urls_and_citations(txt)
    if not txt:
        return ""

    lines = [ln.rstrip() for ln in txt.splitlines()]
    meta_line_patterns = [
        r"^(?:はい[、,！!]?\s*)?(?:x|twitter|ツイッター)?(?:に|の|用)?(?:投稿(?:できる|する)?(?:文面|文章|テキスト|ポスト|形)|ポスト|ツイート)(?:案|文面|形)?(?:で|を)?(?:作成|生成|整え|まとめ|用意|仕上げ)(?:いた|し)?ました[。！!]?$",
        r"^(?:上記の(?:とおり|通り|内容|文面|文章)?(?:で)?|こちらで|ご希望に(?:合わせて|沿って))?(?:ポスト|投稿|ツイート)(?:文|案|メッセージ)?を?(?:作成|生成|整え|まとめ|用意|仕上げ)(?:いた|し)?ました[。！!]?$",
        r"^(?:(?:作成|ご提案)(?:した)?(?:投稿(?:文|案)?|ポスト(?:文|案)?|ツイート(?:文|案)?)|投稿(?:文|案)?|ポスト(?:文|案)?|ツイート(?:文|案)?|以下|こちら)(?:は|が)?(?:こちら|以下)(?:です|になります)[。：:！!]?$",
        r"^(?:かしこまりました|承知しました|承知いたしました|了解しました|わかりました|もちろん(?:です)?)[。！!]?$",
        r"^(?:【(?:x|twitter)?(?:投稿文?|ポスト文?|ツイート文?|本文|案\s*\d*)】)$",
        r"^(?:いかが(?:でしょうか|ですか)|ご(?:希望|要望)があれば.*?(?:修正|調整).*?|他(?:のパターン|案).*?|必要に(?:応じて|応じ).*?調整.*?)[。？?！!]?$",
        r"^[（(]?(?:文字数|合計)?[:：]?\s*\d+\s*文字[)）]?$",
        r"^[-_=*]{3,}$",
    ]
    while lines:
        first_ln = lines[0].strip()
        if not first_ln or _is_ui_noise_line(first_ln) or any(re.fullmatch(p, first_ln, flags=re.IGNORECASE) for p in meta_line_patterns):
            lines.pop(0)
        else:
            break
    while lines:
        last_ln = lines[-1].strip()
        if not last_ln or _is_ui_noise_line(last_ln) or any(re.fullmatch(p, last_ln, flags=re.IGNORECASE) for p in meta_line_patterns):
            lines.pop()
        else:
            break

    # 空行の後に「【ポイント】」「解説：」「文字数：」等の解説ブロックが続く場合は本文だけ残して切り捨てる
    commentary_start_re = re.compile(
        r"^(?:【?(?:ポイント|解説|意図|狙い|工夫した点|作成した意図|注意点|補足|ハッシュタグについて|文字数|出典|参考文献|参考リンク)】?[:：]?|※\s*(?:文字数|上記|必要に|ハッシュタグ|URL)|---+$)"
    )
    for idx in range(1, len(lines)):
        if not lines[idx - 1].strip() and commentary_start_re.match(lines[idx].strip()):
            head_candidate = "\n".join(lines[:idx]).strip()
            if len(head_candidate) >= 12:
                lines = lines[:idx]
                while lines and not lines[-1].strip():
                    lines.pop()
                break

    txt = "\n".join(lines).strip()
    txt = _strip_inline_speaker_and_model_prefix(txt)
    txt = _strip_matching_outer_quotes(txt)
    txt = _strip_urls_and_citations(txt)
    if is_search_or_loading_output(txt) or _is_loading_status_line(txt) or _is_ui_noise_line(txt):
        return ""
    return txt


def _call_openai_compatible(url: str, api_key: str, model: str, sys_prompt: str, user_prompt: str, extra_headers: dict | None = None) -> str:
    headers = dict(extra_headers or {})
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    messages = []
    if str(sys_prompt or "").strip():
        messages.append({"role": "system", "content": sys_prompt})
    messages.append({"role": "user", "content": user_prompt})
    payload = {
        "model": model,
        "messages": messages,
        "temperature": 0.85,
    }
    data = _http_post_json(url, payload, headers=headers)
    choices = data.get("choices") or []
    if not choices:
        raise RuntimeError(f"Empty response: {data}")
    content = choices[0].get("message", {}).get("content", "")
    return clean_generated_post(content)


def _call_gemini_api(api_key: str, custom_url: str, model: str, sys_prompt: str, user_prompt: str) -> str:
    model_name = model or DEFAULT_MODELS["gemini"]
    if custom_url:
        endpoint = custom_url
    else:
        endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent?key={api_key}"
    payload: dict = {
        "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
        "generationConfig": {"temperature": 0.85},
    }
    if str(sys_prompt or "").strip():
        payload["systemInstruction"] = {"parts": [{"text": sys_prompt}]}
    headers = {"x-goog-api-key": api_key} if (custom_url and api_key) else {}
    data = _http_post_json(endpoint, payload, headers=headers)
    cands = data.get("candidates") or []
    if not cands:
        raise RuntimeError(f"Gemini no candidates: {data}")
    parts = cands[0].get("content", {}).get("parts") or []
    text = "".join(p.get("text", "") for p in parts)
    return clean_generated_post(text)


def _call_claude_api(api_key: str, custom_url: str, model: str, sys_prompt: str, user_prompt: str) -> str:
    endpoint = custom_url or "https://api.anthropic.com/v1/messages"
    payload: dict = {
        "model": model or DEFAULT_MODELS["claude"],
        "max_tokens": 512,
        "messages": [{"role": "user", "content": user_prompt}],
    }
    if str(sys_prompt or "").strip():
        payload["system"] = sys_prompt
    headers = {
        "x-api-key": api_key,
        "anthropic-version": "2023-06-01",
    }
    data = _http_post_json(endpoint, payload, headers=headers)
    blocks = data.get("content") or []
    text = "".join(b.get("text", "") for b in blocks if b.get("type") == "text")
    return clean_generated_post(text)


def _call_ollama_api(custom_url: str, model: str, sys_prompt: str, user_prompt: str) -> str:
    base = (custom_url or "http://127.0.0.1:11434").rstrip("/")
    chosen_model = model
    if not chosen_model:
        try:
            tags = _http_get_json(f"{base}/api/tags", timeout=3)
            models = [m.get("name") for m in tags.get("models", []) if m.get("name")]
            chosen_model = models[0] if models else DEFAULT_MODELS["ollama"]
        except Exception:
            chosen_model = DEFAULT_MODELS["ollama"]
    endpoint = base if base.endswith("/api/chat") else f"{base}/api/chat"
    messages = []
    if str(sys_prompt or "").strip():
        messages.append({"role": "system", "content": sys_prompt})
    messages.append({"role": "user", "content": user_prompt})
    payload = {
        "model": chosen_model,
        "stream": False,
        "messages": messages,
    }
    data = _http_post_json(endpoint, payload, timeout=90)
    text = data.get("message", {}).get("content", "")
    return clean_generated_post(text)


def _call_lmstudio_api(custom_url: str, api_key: str, model: str, sys_prompt: str, user_prompt: str) -> str:
    base = (custom_url or "http://127.0.0.1:1234/v1").rstrip("/")
    endpoint = base if base.endswith("/chat/completions") else f"{base}/chat/completions"
    chosen_model = model
    if not chosen_model:
        try:
            models_resp = _http_get_json(endpoint.replace("/chat/completions", "/models"), timeout=3)
            arr = models_resp.get("data") or []
            chosen_model = arr[0].get("id") if arr else DEFAULT_MODELS["lmstudio"]
        except Exception:
            chosen_model = DEFAULT_MODELS["lmstudio"]
    return _call_openai_compatible(endpoint, api_key or "lm-studio", chosen_model, sys_prompt, user_prompt)


def _call_duckai_http(model: str, sys_prompt: str, user_prompt: str) -> str:
    cj = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
    status_req = urllib.request.Request(
        "https://duckduckgo.com/duckchat/v1/status",
        headers={
            "x-vqd-accept": "1",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Referer": "https://duckduckgo.com/",
        },
    )
    with opener.open(status_req, timeout=15) as r:
        vqd = r.headers.get("x-vqd-4", "")
    if not vqd:
        raise RuntimeError("Duck.ai VQD token取得失敗")
    combined = f"{sys_prompt}\n\n{user_prompt}" if str(sys_prompt or "").strip() else user_prompt
    payload = json.dumps({
        "model": model or DEFAULT_MODELS["duckai"],
        "messages": [{"role": "user", "content": combined}],
    }).encode("utf-8")
    chat_req = urllib.request.Request(
        "https://duckduckgo.com/duckchat/v1/chat",
        data=payload,
        headers={
            "Content-Type": "application/json",
            "x-vqd-4": vqd,
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Origin": "https://duckduckgo.com",
            "Referer": "https://duckduckgo.com/",
        },
        method="POST",
    )
    out = []
    with opener.open(chat_req, timeout=45) as resp:
        for raw_line in resp:
            line = raw_line.decode("utf-8", errors="replace").strip()
            if not line.startswith("data:"):
                continue
            body = line[5:].strip()
            if body == "[DONE]":
                break
            try:
                obj = json.loads(body)
                if obj.get("message"):
                    out.append(obj["message"])
                    if len(out) >= 4:
                        partial = clean_generated_post("".join(out))
                        if is_ai_refusal_response(partial):
                            raise AIRefusalError(f"duckai が生成を拒否しました（ポリシー制限）: {partial[:80]}")
            except AIRefusalError:
                raise
            except Exception:
                pass
    res = clean_generated_post("".join(out))
    if not res:
        raise RuntimeError("Duck.ai 空レスポンス")
    if is_ai_refusal_response(res):
        raise AIRefusalError(f"duckai が生成を拒否しました（ポリシー制限）: {res[:80]}")
    return res


def _call_deepai_http(api_key: str, custom_url: str, sys_prompt: str, user_prompt: str) -> str:
    endpoint = custom_url or "https://api.deepai.org/api/text-generator"
    headers = {"User-Agent": "XAutoPost-AI/1.0"}
    if api_key:
        headers["api-key"] = api_key
    boundary = f"----XBotForm{random.randint(100000, 999999)}"
    combined = f"{sys_prompt}\n\n{user_prompt}" if str(sys_prompt or "").strip() else user_prompt
    body = (
        f"--{boundary}\r\n"
        f'Content-Disposition: form-data; name="text"\r\n\r\n'
        f"{combined}\r\n"
        f"--{boundary}--\r\n"
    ).encode("utf-8")
    headers["Content-Type"] = f"multipart/form-data; boundary={boundary}"
    req = urllib.request.Request(endpoint, data=body, headers=headers, method="POST")
    with urllib.request.urlopen(req, timeout=45) as resp:
        data = json.loads(resp.read().decode("utf-8", errors="replace"))
    out = data.get("output") or ""
    if not out:
        raise RuntimeError(f"DeepAI error: {data}")
    return clean_generated_post(out)


def _call_pollinations_http(api_key: str, custom_url: str, model: str, sys_prompt: str, user_prompt: str) -> str:
    chosen_model = model or DEFAULT_MODELS.get("pollinations", "openai")
    if custom_url:
        return _call_openai_compatible(custom_url, api_key, chosen_model, sys_prompt, user_prompt)

    messages = []
    if str(sys_prompt or "").strip():
        messages.append({"role": "system", "content": sys_prompt})
    messages.append({"role": "user", "content": user_prompt})
    headers = {
        "Content-Type": "application/json",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    }
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"

    last_err: Exception | None = None
    # 1. OpenAI互換エンドポイント
    for endpoint in ("https://text.pollinations.ai/openai", "https://gen.pollinations.ai/v1/chat/completions"):
        try:
            payload = {
                "model": chosen_model,
                "messages": messages,
                "temperature": 0.85,
                "seed": random.randint(1, 999999),
            }
            req = urllib.request.Request(endpoint, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST")
            with urllib.request.urlopen(req, timeout=45) as resp:
                raw = resp.read().decode("utf-8", errors="replace")
            try:
                data = json.loads(raw)
                choices = data.get("choices") or []
                content = choices[0].get("message", {}).get("content", "") if choices else (data.get("output") or raw)
            except Exception:
                content = raw
            cleaned = clean_generated_post(content)
            if cleaned:
                return cleaned
        except Exception as exc:
            last_err = exc

    # 2. シンプル POST / GET エンドポイント（ログイン・API不要）
    try:
        payload_simple = {
            "messages": messages,
            "model": chosen_model,
            "seed": random.randint(1, 999999),
            "private": True,
        }
        req2 = urllib.request.Request(
            "https://text.pollinations.ai/",
            data=json.dumps(payload_simple).encode("utf-8"),
            headers=headers,
            method="POST",
        )
        with urllib.request.urlopen(req2, timeout=45) as resp2:
            raw2 = resp2.read().decode("utf-8", errors="replace")
        cleaned2 = clean_generated_post(raw2)
        if cleaned2:
            return cleaned2
    except Exception as exc:
        last_err = exc

    try:
        combined = f"{sys_prompt}\n\n{user_prompt}" if str(sys_prompt or "").strip() else user_prompt
        q = urllib.parse.quote(combined[:1800], safe="")
        get_url = f"https://text.pollinations.ai/{q}?model={urllib.parse.quote(chosen_model)}&seed={random.randint(1, 999999)}"
        req3 = urllib.request.Request(get_url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req3, timeout=45) as resp3:
            raw3 = resp3.read().decode("utf-8", errors="replace")
        cleaned3 = clean_generated_post(raw3)
        if cleaned3:
            return cleaned3
    except Exception as exc:
        last_err = exc

    raise RuntimeError(f"Pollinations error: {last_err}")


def _build_prompt_anchor(combined_prompt: str) -> str:
    """送信したプロンプト末尾の一意な目印文字列（空白除去後末尾20文字など）を作る"""
    lines = [ln.strip() for ln in str(combined_prompt or "").splitlines() if ln.strip()]
    if not lines:
        return ""
    last_ln = lines[-1]
    compact = re.sub(r"\s+", "", last_ln)
    if len(compact) >= 10:
        return compact[-20:]
    joined = re.sub(r"\s+", "", "".join(lines[-2:]))
    return joined[-20:]


def _is_hard_ui_footer_line(line: str) -> bool:
    """ページ下部UI（スクロールボタン・免責フッター等）の明確な境界行か判定する"""
    s = str(line or "").strip()
    if not s or len(s) > 120:
        return False
    low = re.sub(r"\s+", " ", s).lower()
    hard_markers = (
        "最新の回答へ移動",
        "最新へ移動",
        "最下部へ移動",
        "scroll to bottom",
        "scroll to latest",
        "すべてのチャットは非公開",
        "aiは間違える可能性",
        "aiは間違いを犯すこと",
        "chats are private and not used to train ai models",
        "ai can make mistakes",
        "check important info",
    )
    return any(m in low for m in hard_markers)


def _is_loading_status_line(line: str) -> bool:
    """AIチャットUIの『応答を生成しています』『ウェブを検索しています』等の検索・生成中プレースホルダ文字列か判定する"""
    s = re.sub(r"\s+", " ", str(line or "").strip()).lower()
    if not s or len(s) > 120:
        return False
    if re.fullmatch(
        r"(?:応答|回答|返信|メッセージ|テキスト|文章)?を?(?:生成|作成)(?:していま?す|中)[.。…]*",
        s,
    ):
        return True
    if re.fullmatch(
        r"(?:考え|思考|推論|入力|処理|読み込み|ロード|準備|分析|検索|調査|リサーチ|確認|取得)中[.。…]*",
        s,
    ):
        return True
    if re.fullmatch(
        r"(?:ウェブ|web|インターネット|ネット|最新情報|ソース|情報源|参照元|サイト|ページ|リンク|出典|検索結果)?(?:を|について|の)?(?:検索|調査|リサーチ|読み込み|読み取り|確認|取得|分析|収集|準備)(?:していま?す|中です|中)[.。…]*",
        s,
    ):
        return True
    if re.fullmatch(
        r"(?:searching(?:\s+the\s+web|\s+online|\s+for|\s+sources?)?|web\s+search|browsing(?:\s+the\s+web)?|looking\s+up|reading(?:\s+(?:sources?|pages?|web|results?))?|checking(?:\s+sources?)?|reviewing(?:\s+sources?)?|gathering(?:\s+(?:sources?|information|results?))?|fetching|thinking|reasoning|generating(?:\s+(?:a\s+)?(?:response|reply|answer|text|message))?|loading|typing|analyzing|working(?:\s+on\s+it)?)(?:\s+[^。！？]{0,40})?[.。…]*",
        s,
    ):
        return True
    if re.fullmatch(
        r"(?:\d+\s*(?:ステップ|steps?|件のサイト|件のソース|sources?|sites?|pages?|results?)|ステップ\s*\d+)(?:\s*(?:を検索中|を検索しています|を確認中|を読み込み中|found|read|searched))?[.。…]*",
        s,
    ):
        return True
    if (
        len(s) <= 80
        and not any(ch in s for ch in "。！？!?")
        and re.search(
            r"(?:ウェブを検索|web検索|webを検索|検索しています|検索中|サイトを読み込み|ソースを確認|情報を取得中|searching\s+the\s+web|searching\s+for|browsing|looking\s+up|reading\s+sources)",
            s,
        )
    ):
        return True
    return False


def is_search_or_loading_output(text: str) -> bool:
    """
    AIのWeb検索中・思考中・読み込み中の途中ステータス文字列のみで構成されているか判定する。
    完了した投稿本文と誤認してXへ投稿することを防ぐための最終ガード。
    """
    s = str(text or "").strip()
    if not s:
        return True
    lines = [ln.strip() for ln in s.splitlines() if ln.strip()]
    if not lines:
        return True
    if all(_is_loading_status_line(ln) for ln in lines):
        return True
    if len(s) <= 95:
        low = re.sub(r"\s+", " ", s).lower()
        if re.search(
            r"(?:ウェブを検索|webを検索|web検索中|インターネットを検索|最新情報を検索|検索していま?す|サイトを読み込|ソースを確認|searching\s+the\s+web|searching\s+for\s+|gathering\s+sources|checking\s+sources|reading\s+sources|generating\s+(?:response|reply|answer)|応答を生成していま?す|回答を準備していま?す)",
            low,
        ):
            return True
    return False


def _is_web_error_line(line: str) -> bool:
    """Web AIチャットが表示するレート制限・エラーメッセージか判定する"""
    s = re.sub(r"\s+", " ", str(line or "").strip()).lower()
    if not s or len(s) > 160:
        return False
    err_markers = (
        "something went wrong",
        "an error occurred",
        "too many requests",
        "rate limit",
        "please try again",
        "unable to generate",
        "network error",
        "failed to load",
        "エラーが発生しました",
        "問題が発生しました",
        "リクエストが多すぎます",
        "もう一度お試しください",
        "時間を置いてお試し",
        "生成できませんでした",
    )
    return any(m in s for m in err_markers)


def _is_ui_noise_line(line: str, extra_ui_set: set[str] | None = None) -> bool:
    s = str(line or "").strip()
    if not s:
        return True
    low = re.sub(r"\s+", " ", s).lower()
    if extra_ui_set and len(s) <= 50 and not any(ch in s for ch in "。！？!?") and low in extra_ui_set:
        return True
    if _is_hard_ui_footer_line(s) or _is_loading_status_line(s) or _is_web_error_line(s):
        return True
    noise_exact = {
        "copy", "copy code", "コピー", "コードをコピー",
        "regenerate", "再生成", "retry", "やり直す", "もう一度試す", "再試行",
        "share", "共有", "download", "ダウンロード", "edit", "編集",
        "feedback", "good response", "bad response",
        "良い回答", "悪い回答", "高く評価", "低く評価", "いいね", "よくない",
        "new chat", "新しいチャット", "clear", "クリア", "履歴を消去", "チャットを消去",
        "send", "送信", "stop", "停止", "生成を停止", "stop generating",
        "ask anything", "ask duck.ai", "何でも聞いてください", "メッセージを入力",
        "message duck.ai", "duck.ai", "draft", "下書き", "ドラフト", "show draft",
        "text", "plaintext", "plain text", "markdown", "md",
        "投稿文はこちらです。", "投稿文はこちらです",
        "最新の回答へ移動", "下にスクロール", "scroll to bottom", "scroll down",
        "ツール", "tools", "速い", "fast", "思考", "thinking", "pro",
        "思考プロセス", "推論を表示", "show thinking", "show more", "もっと見る",
        "thinking...", "考え中...", "生成中...", "typing...",
        "ai can make mistakes.", "ai can make mistakes",
        "aiは間違いを犯すことがあります。", "aiは間違いを犯すことがあります",
        "aiは間違える可能性があります。", "aiは間違える可能性があります",
        "すべてのチャットは非公開です。", "すべてのチャットは非公開です。 aiは間違える可能性があります。",
        "chats are private and not used to train ai models.",
        "privacy", "terms", "プライバシー", "利用規約",
        "duck.aiの発言", "あなたの発言", "aiの発言", "assistant said", "duck.ai said",
    }
    if low in noise_exact:
        return True
    if len(s) <= 60 and not any(ch in s for ch in "。！？!?"):
        # 「下書き コピー」「text コピー」「コピー 共有 ダウンロード」等の複合UIヘッダー/ツールバー行
        toks = [t for t in re.split(r"[\s\t|/・:：]+", low) if t]
        if toks and all(t in noise_exact for t in toks):
            return True
    if len(s) <= 45:
        # 例: "Duck.aiの発言", "ChatGPTの発言", "GPT-6 Luna", "Claude 3.5 Haiku", "Llama 3.3 70B", "o3-mini"
        if re.fullmatch(
            r"(?:duck\.ai|chatgpt|gemini|claude|grok|perplexity|copilot|deepseek|qwen|mistral|mixtral|venice|talkai|deepai|llama|ai|assistant|bot|gpt[-\s0-9a-z._]*|あなた|ユーザー|質問者|回答者)の発言[:：]?",
            low,
        ):
            return True
        if re.fullmatch(
            r"(?:duck\.ai|chatgpt|gemini|claude|grok|perplexity|copilot|deepseek|qwen|mistral|mixtral|venice|talkai|deepai|llama|ai|assistant|bot|you|user)\s+said[:：]?",
            low,
        ):
            return True
        if re.fullmatch(
            r"(?:gpt|chatgpt|claude|llama|mistral|mixtral|gemini|grok|deepseek|qwen|sonar|venice|o[134])[-\s0-9a-zA-Z._/:()]*",
            low,
        ):
            return True
    if len(s) <= 65:
        if re.fullmatch(
            r"(?:"
            r"\d+(?:\.\d+)?\s*(?:秒|s|ms|分|m)\s*(?:かかりました|考えました|思考しました|推論しました)(?:\s*[·・•|/]\s*\d+\s*(?:ステップ|steps?|件))?(?:\s*[>›»])?"
            r"|(?:thought|reasoned|worked|thinking)\s+for\s+\d+(?:\.\d+)?\s*(?:s|sec(?:onds?)?|m|min(?:utes?)?)(?:\s*[·・•|/]\s*\d+\s*steps?)?(?:\s*[>›»])?"
            r"|\d+(?:\.\d+)?s\s*[·・•|/]\s*\d+\s*steps?(?:\s*[>›»])?"
            r")",
            low,
        ):
            return True
    if re.fullmatch(r"\d+\s*/\s*\d+", low) or re.fullmatch(r"[・•.\-_=|/\\#*]+", low):
        return True
    return False


_PROMPT_LEAK_MARKERS = (
    "# 導入文",
    "# あなたの役割",
    "# キャラ設定",
    "# ターゲット層",
    "# ポストの目的",
    "# アカウント知識DB",
    "# 投稿テーマ（切り口）",
    "# 具体的なCTA（行動喚起）",
    "# 口調・文体ルール",
    "# 今回のポスト条件・依頼内容",
    "# ポスト作成指示",
    "# 作成方針（自動選定）",
    "# NGルール",
    "# 出力ルール",
    "# 00. 導入文",
    "# 01. あなたの役割",
    "# 02. キャラ設定",
    "# 03. ターゲット層",
    "# 04. ポストの目的",
    "# 05. アカウント知識DB",
    "# 06. 投稿テーマ（切り口）",
    "# 07. 具体的なCTA（行動喚起）",
    "# 08. 口調・文体ルール",
    "# 09. 今回のポスト条件・依頼内容",
    "# 10. ポスト作成指示",
    "# 11. 作成方針（自動選定）",
    "# 12. NGルール",
    "# 13. 出力ルール",
    "# 01. アカウントの役割・発信目的",
    "# 02. キャラクター設定",
    "# 03. 強み・アピールポイント（USP）",
    "# 04. ターゲット層・読者心理",
    "# 05. 発信する専門知識・前提情報",
    "# 06. 投稿の目的・役割",
    "# 07. 投稿テーマ・カテゴリー",
    "# 08. 投稿の切り口・視点",
    "# 09. 投稿作成ルール・構成",
    "# 10. 口調・文体ルール",
    "# 11. 情報の正確性・信頼性",
    "# 12. CTA・読者への行動設計",
    "# 13. お手本サンプル",
    "# 14. NGルール",
    "# 15. 出力ルール",
    "【キャラ設定】",
    "【自店の強み・アピールポイント（USP）】",
    "【ターゲット層】",
    "【投稿テーマ（切り口）】",
    "【プロンプト】",
    "【今回の発信テーマ】",
    "【今回の切り口・トピック】",
    "【具体的なCTA（行動喚起）】",
    "【口調・文体ルール】",
    "【お手本サンプル】",
    "【NGルール】",
    "【出力ルール】",
)


def _contains_prompt_leak(text: str) -> bool:
    s = str(text or "")
    hits = sum(1 for m in _PROMPT_LEAK_MARKERS if m in s)
    return hits >= 2


def _strip_leaked_prompt_prefix(text: str, sent_prompt: str = "") -> str:
    """万一プロンプト見出しが本文先頭に混入していた場合、最後のプロンプト区切り以降だけを取り出す"""
    s = str(text or "")
    if not s:
        return ""
    anchor = _build_prompt_anchor(sent_prompt) if sent_prompt else ""
    if anchor:
        comp_anchor = re.sub(r"\s+", "", anchor)
        cbuf = []
        idx_map = []
        for idx, ch in enumerate(s):
            if not ch.isspace():
                cbuf.append(ch)
                idx_map.append(idx)
        cstr = "".join(cbuf)
        pos = cstr.rfind(comp_anchor)
        if pos >= 0:
            raw_end = idx_map[pos + len(comp_anchor) - 1] + 1
            after = s[raw_end:].strip()
            if after:
                return after
    # 末尾アンカーが折り畳まれて見えない場合は、プロンプト構造に存在するブロック見出し以降をスキップ
    lines = s.splitlines()
    last_prompt_idx = -1
    for i, ln in enumerate(lines):
        st = ln.strip()
        if any(m in st for m in _PROMPT_LEAK_MARKERS):
            last_prompt_idx = i
    if last_prompt_idx >= 0:
        # 最後の見出しの次の値ブロックがプロンプト末尾（出力ルール等）なら、空行の次から返す
        tail_lines = lines[last_prompt_idx + 1:]
        for j, tln in enumerate(tail_lines):
            if not tln.strip() and j + 1 < len(tail_lines):
                cand = "\n".join(tail_lines[j + 1:]).strip()
                if cand and not _contains_prompt_leak(cand):
                    return cand
    return s


def _clean_extracted_web_noise(text: str, ui_tokens: list[str] | None = None, sent_prompt: str = "") -> str:
    """AIチャットUIのボタン表記・発言者名・モデル名・下部ツールバー・免責フッター等を除去する"""
    s = _strip_leaked_prompt_prefix(text, sent_prompt=sent_prompt) if _contains_prompt_leak(text) else str(text or "")
    extra_ui_set: set[str] = set()
    for tok in (ui_tokens or []):
        for part in str(tok or "").splitlines():
            p = re.sub(r"\s+", " ", part.strip()).lower()
            if p and len(p) <= 50 and not any(ch in p for ch in "。！？!?"):
                extra_ui_set.add(p)

    lines = [ln.rstrip() for ln in s.splitlines()]
    # 明確な下部UIフッター境界が見つかった場合、その行以降を切り捨てる
    for idx, ln in enumerate(lines):
        if _is_hard_ui_footer_line(ln):
            lines = lines[:idx]
            break

    while lines and _is_ui_noise_line(lines[0], extra_ui_set):
        lines.pop(0)
    while lines and _is_ui_noise_line(lines[-1], extra_ui_set):
        lines.pop()
    return "\n".join(lines).strip()


def _probe_web_ai_state(
    page,
    before_body: str = "",
    sent_prompt: str = "",
    prompt_anchor: str = "",
) -> dict:
    """
    1回の page.evaluate で
      - 最後のユーザー発言要素（lastUserNode）より後ろにある最新アシスタント回答候補
      - 下書きカード / コードブロック候補（isCard=True）と通常ターン候補の両方
      - 生成中判定 / エラー表示判定 / 回答完了フッターボタン数
    を同時取得する。
    """
    js = r"""
    ({ anchor, anchorShort, promptHead, promptMarkers }) => {
        const compact = (s) => (s || '').replace(/\s+/g, '');
        const cAnchor = compact(anchor);
        const cAnchorShort = compact(anchorShort);
        const sliceAfterAnchor = (txt) => {
            if (!txt) return '';
            const needles = [cAnchor, cAnchorShort].filter(n => n && n.length >= 6);
            if (!needles.length) return txt;
            let cBuf = '';
            const idxMap = [];
            for (let i = 0; i < txt.length; i++) {
                if (!/\s/.test(txt[i])) {
                    cBuf += txt[i];
                    idxMap.push(i);
                }
            }
            for (const nd of needles) {
                const pos = cBuf.lastIndexOf(nd);
                if (pos >= 0) {
                    const rawEnd = idxMap[pos + nd.length - 1] + 1;
                    return txt.slice(rawEnd).trim();
                }
            }
            return txt;
        };

        const isActuallyVisible = (el) => {
            if (!el || el.nodeType !== 1) return false;
            if (typeof el.checkVisibility === 'function') {
                try {
                    if (!el.checkVisibility({ checkOpacity: true, checkVisibilityCSS: true })) {
                        return false;
                    }
                } catch (_) {}
            }
            let cur = el;
            while (cur && cur.nodeType === 1) {
                if (cur.hidden) return false;
                if (cur.getAttribute && cur.getAttribute('aria-hidden') === 'true') return false;
                const st = window.getComputedStyle(cur);
                if (!st || st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity || '1') <= 0.01) {
                    return false;
                }
                if (cur === document.body) break;
                cur = cur.parentElement;
            }
            const r = el.getBoundingClientRect();
            return r.width > 0 && r.height > 0;
        };

        const collectUiTokens = (root) => {
            const toks = [];
            if (root && root.querySelectorAll) {
                const btns = root.querySelectorAll('button, [role="button"]');
                btns.forEach((el) => {
                    const t = (el.innerText || '').trim();
                    if (t && t.length <= 50 && !/[。！？!?]/.test(t)) toks.push(t);
                    const aria = (el.getAttribute && el.getAttribute('aria-label')) ? el.getAttribute('aria-label').trim() : '';
                    if (aria && aria.length <= 50 && !/[。！？!?]/.test(aria)) toks.push(aria);
                    // カードヘッダー（「下書き | コピー」のような短い親バー）もUIトークンとして収集
                    const p = el.parentElement;
                    if (p && p !== root && p.querySelectorAll && !p.querySelector('p, pre, code, article')) {
                        const pt = (p.innerText || '').trim();
                        if (pt && pt.length <= 40 && !/[。！？!?]/.test(pt)) toks.push(pt);
                    }
                });
                const chromeEls = root.querySelectorAll('nav, footer, aside, header, [role="toolbar"]');
                chromeEls.forEach((el) => {
                    if (el.querySelector && el.querySelector('p, pre, code, article')) return;
                    const t = (el.innerText || '').trim();
                    if (t && t.length <= 50 && !/[。！？!?]/.test(t)) toks.push(t);
                });
            }
            return toks;
        };

        // 1) 生成中・Web検索中判定
        let generating = false;
        let searching = false;
        const btns = document.querySelectorAll('button, [role="button"]');
        for (const b of btns) {
            if (b.disabled || (b.getAttribute && b.getAttribute('aria-disabled') === 'true')) continue;
            if (!isActuallyVisible(b)) continue;
            const aria = (b.getAttribute && b.getAttribute('aria-label')) ? b.getAttribute('aria-label').trim().toLowerCase() : '';
            const title = (b.getAttribute && b.getAttribute('title')) ? b.getAttribute('title').trim().toLowerCase() : '';
            const tid = (b.getAttribute && b.getAttribute('data-testid')) ? b.getAttribute('data-testid').trim().toLowerCase() : '';
            const txt = (b.innerText || b.textContent || '').trim().toLowerCase();
            if (
                aria.includes('stop') || aria.includes('cancel') || aria.includes('abort') ||
                aria.includes('停止') || aria.includes('ストップ') || aria.includes('中断') || aria.includes('中止') || aria.includes('キャンセル') ||
                title.includes('stop') || title.includes('cancel') || title.includes('停止') || title.includes('中止') ||
                tid.includes('stop') || tid.includes('abort') ||
                txt === '生成を停止' || txt === '検索を停止' || txt === 'stop generating' || txt === 'stop' || txt === '停止' || txt === '中止'
            ) {
                generating = true;
                break;
            }
            const formEl = b.closest ? b.closest('form') : null;
            if (formEl || (b.parentElement && b.parentElement.querySelector && b.parentElement.querySelector('textarea, [contenteditable="true"]'))) {
                const svg = b.querySelector('svg');
                if (svg) {
                    const rects = svg.querySelectorAll('rect');
                    const others = svg.querySelectorAll('path, circle, polygon, polyline, line');
                    if (
                        rects.length === 1 &&
                        others.length <= 1 &&
                        !aria.includes('send') && !aria.includes('送信') &&
                        !aria.includes('mic') && !aria.includes('voice') && !aria.includes('ボイス') && !aria.includes('音声') && !aria.includes('マイク') &&
                        !aria.includes('attach') && !aria.includes('upload') && !aria.includes('添付') &&
                        !title.includes('send') && !title.includes('送信') && !title.includes('ボイス') && !title.includes('音声')
                    ) {
                        generating = true;
                        break;
                    }
                }
            }
        }

        const mainRoot = document.querySelector('main') || document.body;
        if (mainRoot && mainRoot.querySelectorAll) {
            const busyEls = mainRoot.querySelectorAll('[aria-busy="true"], [data-is-streaming="true"], [data-streaming="true"], [role="progressbar"], [data-testid*="searching" i], [data-testid*="spinner" i], [class*="animate-spin" i], [class*="streaming" i]');
            for (const busyEl of busyEls) {
                if (busyEl.closest && busyEl.closest('header, nav, aside, form')) continue;
                if (isActuallyVisible(busyEl)) {
                    generating = true;
                    break;
                }
            }
        }
        const mainText = (mainRoot && mainRoot.innerText) ? mainRoot.innerText : '';
        if (mainText) {
            const tail = mainText.slice(-1800);
            if (/(?:^|\n)\s*(?:応答|回答|返信|メッセージ)?を?(?:生成|作成)(?:していま?す|中)|(?:考え|思考|推論|入力|処理|読み込み|準備|分析)中|Generating\s*(?:response|reply|answer)?|Thinking(?:\.{0,3}|…)/i.test(tail)) {
                generating = true;
            }
            if (/(?:^|\n)\s*(?:ウェブ|web|インターネット|最新情報|ソース|情報源|サイト|ページ)?を?(?:検索|調査|リサーチ|読み込み|読み取り|確認|取得)(?:していま?す|中)|Searching(?:\s+the\s+web|\s+for|\s+\d+\s*(?:sources?|sites?))?|Browsing(?:\s+the\s+web)?|Looking\s+up|Reading\s+(?:sources?|pages?|web)|Checking\s+sources|Gathering\s+sources/i.test(tail)) {
                searching = true;
                generating = true;
            }
        }

        // 2) 回答完了時の下部アクションボタン数（最後のユーザー発言以降に絞る）
        let footerActionCount = 0;
        const actionBtns = mainRoot ? mainRoot.querySelectorAll('button, [role="button"]') : [];
        // lastUserNode は下で解決されるためここでは全候補を一旦保持し、後で加算する
        const actionCandidates = [];
        for (const b of actionBtns) {
            if (b.closest && b.closest('header, nav, aside, form')) continue;
            if (!isActuallyVisible(b)) continue;
            const aria = (b.getAttribute && b.getAttribute('aria-label')) ? b.getAttribute('aria-label').trim().toLowerCase() : '';
            const title = (b.getAttribute && b.getAttribute('title')) ? b.getAttribute('title').trim().toLowerCase() : '';
            const tid = (b.getAttribute && b.getAttribute('data-testid')) ? b.getAttribute('data-testid').trim().toLowerCase() : '';
            const txt = (b.innerText || b.textContent || '').trim().toLowerCase();
            const meta = `${aria} ${title} ${tid} ${txt}`;
            if (
                meta.includes('good') || meta.includes('bad') || meta.includes('thumb') ||
                meta.includes('like') || meta.includes('dislike') ||
                meta.includes('upvote') || meta.includes('downvote') ||
                meta.includes('helpful') || meta.includes('unhelpful') ||
                meta.includes('regenerate') || meta.includes('retry') ||
                meta.includes('良い') || meta.includes('悪い') || meta.includes('高評価') || meta.includes('低評価') ||
                meta.includes('いいね') || meta.includes('よくない') || meta.includes('役立つ') || meta.includes('役に立たない') ||
                meta.includes('再生成') || meta.includes('やり直') || meta.includes('もう一度')
            ) {
                actionCandidates.push(b);
            }
        }

        // 3) 最後のユーザー発言要素 (lastUserNode) を特定し、その後ろだけから回答を抽出
        let lastUserNode = null;
        if (mainRoot && mainRoot.querySelectorAll) {
            const userSelList = [
                '[data-message-author-role="user"]',
                '[data-author="user"]',
                '[data-role="user"]',
                '[data-testid="user-message"]',
                '[class*="user-message"]',
                '[class*="human-message"]',
            ];
            for (const uSel of userSelList) {
                const uNodes = Array.from(mainRoot.querySelectorAll(uSel)).filter(isActuallyVisible);
                if (uNodes.length) {
                    lastUserNode = uNodes[uNodes.length - 1];
                    break;
                }
            }
            if (!lastUserNode) {
                const probes = [promptHead, ...(promptMarkers || [])].filter(Boolean);
                const msgNodes = Array.from(mainRoot.querySelectorAll('article, section, [data-testid], [class*="message"], [class*="turn"], div'));
                let bestCandidate = null;
                for (let i = msgNodes.length - 1; i >= 0; i--) {
                    const el = msgNodes[i];
                    if (el.closest && el.closest('form, header, nav, aside, footer')) continue;
                    if (el.querySelector && el.querySelector('textarea, [contenteditable="true"]')) continue;
                    if (!isActuallyVisible(el)) continue;
                    const t = (el.innerText || '').trim();
                    if (!t || t.length > 8000) continue;
                    const hit = probes.some(p => t.includes(p));
                    if (hit) {
                        // もし既に選んだ子要素の祖先なら親は選ばない（最も具体的なメッセージ要素を保持）
                        if (bestCandidate && el.contains(bestCandidate)) continue;
                        bestCandidate = el;
                    }
                }
                if (bestCandidate) lastUserNode = bestCandidate;
            }
        }

        const isAfterLastUser = (el) => {
            if (!lastUserNode) return true;
            if (el === lastUserNode || el.contains(lastUserNode) || lastUserNode.contains(el)) return false;
            return (lastUserNode.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0;
        };

        for (const ab of actionCandidates) {
            if (!lastUserNode || isAfterLastUser(ab)) {
                footerActionCount++;
            }
        }

        const BLOCK_TAGS = new Set([
            'DIV', 'P', 'LI', 'BR', 'PRE', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6',
            'BLOCKQUOTE', 'ARTICLE', 'SECTION', 'TR', 'UL', 'OL',
        ]);
        const isSkippedChromeEl = (el) => {
            if (!el || el.nodeType !== 1) return false;
            const tag = el.tagName;
            if (tag === 'BUTTON' || tag === 'SUMMARY' || tag === 'SVG' || tag === 'NAV' || tag === 'HEADER' || tag === 'FOOTER' || tag === 'ASIDE' || tag === 'TEXTAREA' || tag === 'INPUT' || tag === 'SELECT' || tag === 'SCRIPT' || tag === 'STYLE') {
                return true;
            }
            const role = (el.getAttribute && el.getAttribute('role')) ? el.getAttribute('role').toLowerCase() : '';
            if (role === 'button' || role === 'toolbar' || role === 'navigation') return true;
            if (el.getAttribute && el.getAttribute('aria-hidden') === 'true') return true;
            if (!isActuallyVisible(el)) return true;
            const r = el.getBoundingClientRect();
            // sr-only / visually-hidden (1px x 1px 等) を除外
            if (r.width <= 2 && r.height <= 2) return true;
            // Venice 等の思考時間トグル（「5sかかりました · 1ステップ」）や折り畳みトグルを除外
            if (el.hasAttribute && el.hasAttribute('aria-expanded') && !el.querySelector('p, pre, code, article')) {
                const rawExp = (el.innerText || '').trim();
                if (rawExp.length <= 65 && !/[。！？!?]/.test(rawExp)) return true;
            }
            const rawSelf = (el.innerText || '').trim();
            if (rawSelf.length <= 65 && /^(?:\d+(?:\.\d+)?\s*(?:s|ms|秒|分|m)\s*(?:かかりました|考えました|思考しました)|(?:thought|reasoned|worked)\s+for\s+\d+|\d+(?:\.\d+)?s\s*[·・•|/]\s*\d+\s*steps?|思考プロセス|推論プロセス)/i.test(rawSelf)) {
                return true;
            }
            // ボタンを含む短いカードヘッダー行（「下書き | コピー」等）を除外
            if (el.querySelector && el.querySelector('button, [role="button"]') && !el.querySelector('p, pre, code, article')) {
                if (rawSelf.length <= 45 && !/[。！？!?]/.test(rawSelf)) return true;
            }
            return false;
        };
        const extractCleanDomText = (root, rangeFilter) => {
            if (!root) return '';
            const parts = [];
            const walk = (node) => {
                if (!node) return;
                if (rangeFilter && !rangeFilter(node)) return;
                if (node.nodeType === 3) {
                    const v = node.nodeValue || '';
                    if (v) parts.push(v);
                    return;
                }
                if (node.nodeType !== 1) return;
                if (isSkippedChromeEl(node)) return;
                if (node.tagName === 'BR') {
                    parts.push('\n');
                    return;
                }
                const isBlk = BLOCK_TAGS.has(node.tagName);
                if (isBlk && parts.length && !String(parts[parts.length - 1]).endsWith('\n')) {
                    parts.push('\n');
                }
                for (const ch of node.childNodes) {
                    walk(ch);
                }
                if (isBlk && parts.length && !String(parts[parts.length - 1]).endsWith('\n')) {
                    parts.push('\n');
                }
            };
            walk(root);
            return parts.join('').replace(/\n{3,}/g, '\n\n').trim();
        };

        // lastUserNode が見つかった場合、その要素の後ろ〜入力フォーム直前までの範囲テキストもクリーンに取る
        let afterUserRangeText = '';
        if (lastUserNode && mainRoot) {
            try {
                const composer = mainRoot.querySelector('form, textarea, [contenteditable="true"]');
                afterUserRangeText = extractCleanDomText(mainRoot, (nd) => {
                    if (nd === mainRoot) return true;
                    if (nd.contains && nd.contains(lastUserNode)) return true;
                    if (nd === lastUserNode || lastUserNode.contains(nd)) return false;
                    if ((lastUserNode.compareDocumentPosition(nd) & Node.DOCUMENT_POSITION_FOLLOWING) === 0) return false;
                    if (composer && !composer.contains(lastUserNode)) {
                        if (nd === composer || composer.contains(nd)) return false;
                        if ((composer.compareDocumentPosition(nd) & Node.DOCUMENT_POSITION_PRECEDING) === 0 && !nd.contains(composer)) return false;
                    }
                    return true;
                });
            } catch (_) {}
        }

        // 4) アシスタント回答候補（カード/pre 候補 と 通常ターン候補）を収集
        const cardSelectors = [
            'main pre code',
            'main pre',
        ];
        const turnSelectors = [
            '[data-message-author-role="assistant"]',
            '[data-author="assistant"]',
            '[data-role="assistant"]',
            '[data-testid="assistant-message"]',
            '[data-testid*="assistant"]',
            'model-response',
            '.font-claude-response',
            '.message.bot',
            '[class*="bot-message"]',
            '[class*="ai-message"]',
            '[class*="assistant-message"]',
            '[data-testid="conversation-turn"]',
            '[data-testid="chat-message"]',
            '[data-testid="message"]',
            'article',
            'main [class*="markdown"]',
            'main [class*="prose"]',
            '.prose',
        ];

        const candidates = [];
        const seenCand = new Set();
        const pushCandidates = (sels, isCard, requireAfterUser) => {
            for (const sel of sels) {
                const nodes = Array.from(document.querySelectorAll(sel));
                for (let i = nodes.length - 1; i >= 0; i--) {
                    const node = nodes[i];
                    if (node.closest && node.closest('header, nav, aside, footer, form')) continue;
                    if (node.querySelector && node.querySelector('textarea, [contenteditable="true"]')) continue;
                    if (!isActuallyVisible(node)) continue;
                    const afterU = isAfterLastUser(node);
                    if (requireAfterUser && !afterU) continue;
                    let txt = extractCleanDomText(node) || (node.innerText || '').trim();
                    if (!txt) continue;
                    const compTxt = compact(txt);
                    if ((cAnchor && compTxt.includes(cAnchor)) || (cAnchorShort && cAnchorShort.length >= 6 && compTxt.includes(cAnchorShort))) {
                        txt = sliceAfterAnchor(txt);
                    } else if (!afterU && promptHead && txt.startsWith(promptHead)) {
                        continue;
                    }
                    if (txt && txt.length >= 4 && txt.length <= 12000) {
                        const key = `${isCard ? 'C' : 'T'}:${txt}`;
                        if (!seenCand.has(key)) {
                            seenCand.add(key);
                            candidates.push({
                                text: txt,
                                isCard,
                                afterUser: afterU,
                                uiTokens: collectUiTokens(node),
                            });
                            if (candidates.length >= 16) return;
                        }
                    }
                }
                if (candidates.length >= 16) return;
            }
        };

        if (lastUserNode) {
            pushCandidates(cardSelectors, true, true);
            pushCandidates(turnSelectors, false, true);
        }
        if (candidates.length === 0) {
            pushCandidates(cardSelectors, true, false);
            pushCandidates(turnSelectors, false, false);
        }

        const bodyTxt = mainText || ((document.body && document.body.innerText) ? document.body.innerText : '');
        const compBody = compact(bodyTxt);
        const bodyTail = ((cAnchor && compBody.includes(cAnchor)) || (cAnchorShort && cAnchorShort.length >= 6 && compBody.includes(cAnchorShort)))
            ? sliceAfterAnchor(bodyTxt)
            : '';

        // エラーバナー検出
        let errorBanner = '';
        const tailLow = bodyTxt.slice(-1200).toLowerCase();
        const errPats = [
            'something went wrong', 'an error occurred', 'too many requests',
            'rate limit', 'エラーが発生しました', '問題が発生しました',
            'リクエストが多すぎます', 'もう一度お試しください',
        ];
        for (const ep of errPats) {
            if (tailLow.includes(ep)) {
                errorBanner = ep;
                break;
            }
        }

        return JSON.stringify({
            candidates,
            afterUserRangeText,
            hasUserNode: Boolean(lastUserNode),
            bodyTail,
            body: bodyTxt,
            bodyUiTokens: collectUiTokens(mainRoot),
            generating,
            searching,
            footerActionCount,
            errorBanner,
        });
    }
    """
    prompt_head = (sent_prompt or "").splitlines()[0][:18].strip() if sent_prompt else ""
    anchor_short = (prompt_anchor or "")[-10:]
    try:
        raw_res = page.evaluate(
            js,
            {
                "anchor": prompt_anchor,
                "anchorShort": anchor_short,
                "promptHead": prompt_head,
                "promptMarkers": list(_PROMPT_LEAK_MARKERS),
            },
        )
        if not raw_res:
            return {"text": "", "generating": False, "searching": False, "footer_action_count": 0, "error_banner": ""}
        obj = json.loads(raw_res)
        cands = obj.get("candidates") or []
        after_range_raw = obj.get("afterUserRangeText", "")
        has_user_node = bool(obj.get("hasUserNode"))
        body_tail = obj.get("bodyTail", "")
        cur_body = obj.get("body", "")
        body_ui_tokens = obj.get("bodyUiTokens") or []
        generating = bool(obj.get("generating"))
        searching = bool(obj.get("searching"))
        footer_cnt = int(obj.get("footerActionCount") or 0)
        error_banner = str(obj.get("errorBanner") or "")

        def _looks_like_post_card(p: str) -> bool:
            if not p or len(p) < 12:
                return False
            low_p = p.lstrip()
            # 生JSONやHTMLタグ塊は投稿カード扱いしない
            if low_p.startswith(("{", "[", "<html", "<!doctype")):
                return False
            return True

        best_card_post = ""
        best_card_ext = ""
        best_turn_post = ""
        best_turn_ext = ""

        # afterUser=True の候補を最優先（見つからない場合のみ False も見る）
        has_after_cands = any(bool(c.get("afterUser")) for c in cands)
        filtered_cands = [c for c in cands if (not has_after_cands or c.get("afterUser"))]

        for cand in filtered_cands:
            c_txt = cand.get("text", "")
            c_tokens = cand.get("uiTokens") or body_ui_tokens
            ext = _clean_extracted_web_noise(c_txt, ui_tokens=c_tokens, sent_prompt=sent_prompt)
            post_chk = clean_generated_post(ext)
            if not post_chk or _contains_prompt_leak(post_chk):
                continue
            if cand.get("isCard"):
                if _looks_like_post_card(post_chk) and (not best_card_post or len(post_chk) > len(best_card_post)):
                    best_card_post = post_chk
                    best_card_ext = ext
            else:
                if not best_turn_post or len(post_chk) > len(best_turn_post):
                    best_turn_post = post_chk
                    best_turn_ext = ext

        # もし下書き/コードカードが存在し、ターン全体テキストがそのカード本文を内包しているなら
        # カード内側（「下書き」「投稿文はこちらです」除外済み）を最優先する
        best_extracted = ""
        best_post = ""
        if best_card_post and (not best_turn_post or best_card_post in best_turn_post or len(best_card_post) >= 20):
            best_extracted = best_card_ext
            best_post = best_card_post
        elif best_turn_post:
            best_extracted = best_turn_ext
            best_post = best_turn_post

        # lastUserNode 以降の Range テキストによる補完（クラス名変更に強いフォールバック）
        if has_user_node and after_range_raw:
            range_clean = _clean_extracted_web_noise(after_range_raw, ui_tokens=body_ui_tokens, sent_prompt=sent_prompt)
            range_post = clean_generated_post(range_clean)
            if range_post and not _contains_prompt_leak(range_post):
                if not best_post or (not best_card_post and best_post in range_post and len(range_post) > len(best_post) + 4):
                    best_extracted = range_clean
                    best_post = range_post

        # bodyTail による補完
        tail_clean = _clean_extracted_web_noise(body_tail, ui_tokens=body_ui_tokens, sent_prompt=sent_prompt) if body_tail else ""
        tail_post = clean_generated_post(tail_clean) if tail_clean else ""
        if tail_post and not _contains_prompt_leak(tail_post):
            if not best_post or (not best_card_post and best_post in tail_post and len(tail_post) > len(best_post) + 8):
                best_extracted = tail_clean
                best_post = tail_post

        # 最終フォールバック: before_body との差分行
        if not best_post and cur_body and cur_body != before_body:
            before_set = {re.sub(r"\s+", "", ln) for ln in before_body.splitlines() if ln.strip()}
            prompt_set = {re.sub(r"\s+", "", ln) for ln in sent_prompt.splitlines() if ln.strip()}
            compact_prompt = re.sub(r"\s+", "", sent_prompt)
            new_lines = []
            for ln in cur_body.splitlines():
                st = ln.strip()
                if not st:
                    continue
                comp = re.sub(r"\s+", "", st)
                if comp in before_set or comp in prompt_set:
                    continue
                if len(comp) >= 6 and comp in compact_prompt:
                    continue
                new_lines.append(st)
            if new_lines:
                diff_clean = _clean_extracted_web_noise("\n".join(new_lines), ui_tokens=body_ui_tokens, sent_prompt=sent_prompt)
                diff_post = clean_generated_post(diff_clean)
                if diff_post and not _contains_prompt_leak(diff_post):
                    best_extracted = diff_clean
                    best_post = diff_post

        return {
            "text": best_post or best_extracted,
            "generating": generating,
            "searching": searching,
            "footer_action_count": footer_cnt,
            "error_banner": error_banner,
        }
    except Exception:
        return {"text": "", "generating": False, "searching": False, "footer_action_count": 0, "error_banner": ""}


def _extract_last_assistant_text(
    page,
    before_body: str = "",
    sent_prompt: str = "",
    prompt_anchor: str = "",
) -> str:
    return _probe_web_ai_state(
        page,
        before_body=before_body,
        sent_prompt=sent_prompt,
        prompt_anchor=prompt_anchor,
    ).get("text", "")


def _is_web_ai_still_generating(page) -> bool:
    return bool(_probe_web_ai_state(page).get("generating"))


def _dismiss_nologin_intro_dialogs(page):
    """Duck.ai / TalkAI / Venice 等で初回表示される複数段階の同意・開始ボタンを自動クリック"""
    strong_labels = (
        "get started",
        "agree and continue",
        "agree & continue",
        "i agree",
        "accept",
        "start chatting",
        "同意して続行",
        "同意する",
        "チャットを始める",
        "はじめる",
        "始める",
    )
    dialog_only_labels = (
        "continue",
        "next",
        "ok",
        "次へ",
        "閉じる",
    )
    js_click_intro = """({ strongLabels, dialogLabels }) => {
        const strongSet = new Set(strongLabels.map(x => x.toLowerCase()));
        const dialogSet = new Set(dialogLabels.map(x => x.toLowerCase()));
        const hasChatInput = Array.from(document.querySelectorAll('textarea:not([disabled]):not([name="q"]):not([name="searchbox_input"]), div[contenteditable="true"]'))
            .some(el => {
                const st = window.getComputedStyle(el);
                const r = el.getBoundingClientRect();
                return st && st.display !== 'none' && st.visibility !== 'hidden' && r.width >= 60 && r.height >= 16;
            });
        const els = document.querySelectorAll('button, [role="button"]');
        for (const el of els) {
            if (el.disabled || el.getAttribute('aria-disabled') === 'true') continue;
            const st = window.getComputedStyle(el);
            if (!st || st.display === 'none' || st.visibility === 'hidden') continue;
            const r = el.getBoundingClientRect();
            if (r.width <= 0 || r.height <= 0) continue;
            const txt = (el.innerText || el.textContent || el.getAttribute('aria-label') || '').trim().toLowerCase();
            if (strongSet.has(txt)) {
                el.click();
                return txt;
            }
            if (dialogSet.has(txt)) {
                const inDialog = Boolean(el.closest && el.closest('[role="dialog"], [aria-modal="true"], [class*="modal" i], [class*="dialog" i], [class*="onboarding" i], [class*="consent" i], [class*="privacy" i]'));
                if (inDialog || !hasChatInput) {
                    el.click();
                    return txt;
                }
            }
        }
        return '';
    }"""
    for _ in range(3):
        try:
            clicked = page.evaluate(
                js_click_intro,
                {"strongLabels": list(strong_labels), "dialogLabels": list(dialog_only_labels)},
            )
            if not clicked:
                break
            time.sleep(0.25)
        except Exception:
            break


def _generate_via_fixed_ai_window_impl(
    engine: str,
    custom_url: str,
    sys_prompt: str,
    user_prompt: str,
    app_dir: str | None = None,
    port: int = AI_WINDOW_CDP_PORT,
    logger=None,
) -> str:
    """
    別スレッドで実行するCDP本体（親スレッドの sync_playwright ループと競合させない）。
    """
    from playwright.sync_api import sync_playwright

    target_url = custom_url or WEB_CHAT_URLS.get(engine, "https://duck.ai/")
    if not ensure_fixed_ai_chrome_window(app_dir=app_dir, port=port, initial_url=target_url, logger=logger):
        raise RuntimeError("AI専用固定Chromeウィンドウに接続できませんでした。")

    combined_prompt = f"{sys_prompt}\n\n{user_prompt}" if str(sys_prompt or "").strip() else user_prompt
    prompt_anchor = _build_prompt_anchor(combined_prompt)
    stop_flag_path = os.path.join(app_dir or get_app_dir(), "stop_bot.flag")

    input_selectors = [
        'textarea[name="user-prompt"]:not([disabled])',
        'textarea[id="prompt-textarea"]:not([disabled])',
        'div[id="prompt-textarea"][contenteditable="true"]',
        'textarea[aria-label*="chat" i]:not([disabled])',
        'textarea[aria-label*="prompt" i]:not([disabled])',
        'textarea[placeholder*="Duck.ai" i]:not([disabled])',
        'textarea[placeholder*="Ask" i]:not([disabled])',
        'textarea[placeholder*="聞い" i]:not([disabled])',
        'textarea[placeholder*="質問" i]:not([disabled])',
        'textarea[placeholder*="メッセージ" i]:not([disabled])',
        'textarea[placeholder]:not([disabled]):not([name="q"]):not([name="searchbox_input"]):not([type="search"])',
        'div[contenteditable="true"][role="textbox"]',
        'rich-textarea div[contenteditable="true"]',
        'textarea:not([disabled]):not([name="q"]):not([name="searchbox_input"]):not([type="search"])',
        'div[contenteditable="true"]',
        'form input[type="text"]:not([disabled]):not([name="q"]):not([name="searchbox_input"])',
    ]

    def _find_visible_input(page_obj):
        js_find = """(sels) => {
            for (let i = 0; i < sels.length; i++) {
                const els = document.querySelectorAll(sels[i]);
                for (const el of els) {
                    if (el.closest && el.closest('[role="search"]')) continue;
                    const st = window.getComputedStyle(el);
                    if (!st || st.display === 'none' || st.visibility === 'hidden') continue;
                    const r = el.getBoundingClientRect();
                    if (r.width >= 60 && r.height >= 16) return i;
                }
            }
            return -1;
        }"""
        for frame in [page_obj.main_frame] + [fr for fr in page_obj.frames if fr != page_obj.main_frame]:
            try:
                matched_idx = frame.evaluate(js_find, input_selectors)
                if matched_idx is not None and matched_idx >= 0:
                    loc = frame.locator(input_selectors[matched_idx]).first
                    if loc.count() > 0:
                        return loc
            except Exception:
                pass
        return None

    def _try_click_new_chat(page_obj) -> bool:
        js_new_chat = """() => {
            const sels = [
                'button[aria-label*="New chat" i]',
                'button[aria-label*="New" i]',
                'button[aria-label*="新しいチャット"]',
                'button[title*="New" i]',
                'button[title*="新しい"]',
                '[data-testid*="new-chat" i]',
                'a[aria-label*="New" i]',
            ];
            for (const s of sels) {
                const els = document.querySelectorAll(s);
                for (const el of els) {
                    if (el.disabled) continue;
                    const r = el.getBoundingClientRect();
                    if (r.width > 0 && r.height > 0) {
                        el.click();
                        return true;
                    }
                }
            }
            for (const b of document.querySelectorAll('button, a, [role="button"]')) {
                const t = (b.innerText || '').trim().toLowerCase();
                if (t === 'new chat' || t === '新しいチャット' || t === 'clear chat' || t === 'チャットを消去') {
                    const r = b.getBoundingClientRect();
                    if (r.width > 0 && r.height > 0) {
                        b.click();
                        return true;
                    }
                }
            }
            return false;
        }"""
        try:
            return bool(page_obj.evaluate(js_new_chat))
        except Exception:
            return False

    def _fill_and_submit(page_obj, input_loc) -> None:
        try:
            input_loc.click(timeout=3000)
        except Exception:
            pass
        time.sleep(0.08)

        filled_ok = False
        try:
            input_loc.fill(combined_prompt, timeout=5000)
            filled_ok = True
        except Exception:
            pass

        # React controlled textarea / contenteditable に値が確実に入ったか検証・強制反映
        try:
            cur_len = input_loc.evaluate(
                """(el) => {
                    if ('value' in el) return (el.value || '').length;
                    return (el.innerText || el.textContent || '').length;
                }"""
            )
            if not cur_len or cur_len < min(20, len(combined_prompt)):
                input_loc.evaluate(
                    """(el, text) => {
                        el.focus();
                        if ('value' in el) {
                            const proto = el.tagName === 'TEXTAREA'
                                ? window.HTMLTextAreaElement.prototype
                                : window.HTMLInputElement.prototype;
                            const desc = Object.getOwnPropertyDescriptor(proto, 'value');
                            if (desc && desc.set) desc.set.call(el, text);
                            else el.value = text;
                            el.dispatchEvent(new Event('input', { bubbles: true }));
                            el.dispatchEvent(new Event('change', { bubbles: true }));
                        } else {
                            el.textContent = text;
                            el.dispatchEvent(new InputEvent('input', { bubbles: true, data: text }));
                        }
                    }""",
                    combined_prompt,
                )
                filled_ok = True
        except Exception:
            if not filled_ok:
                page_obj.keyboard.insert_text(combined_prompt)

        time.sleep(0.15)

        def _click_send_btn() -> bool:
            js_click_send = """(el) => {
                const container = el ? (el.closest('form') || el.parentElement?.parentElement || document) : document;
                const btns = Array.from(container.querySelectorAll('button, [role="button"]'));
                const isEnabledVis = (b) => {
                    if (!b || b.disabled || b.getAttribute('aria-disabled') === 'true') return false;
                    const st = window.getComputedStyle(b);
                    if (!st || st.display === 'none' || st.visibility === 'hidden') return false;
                    const r = b.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                };
                const scoreBtn = (b) => {
                    const aria = (b.getAttribute('aria-label') || '').toLowerCase();
                    const title = (b.getAttribute('title') || '').toLowerCase();
                    const tid = (b.getAttribute('data-testid') || '').toLowerCase();
                    const typ = (b.getAttribute('type') || '').toLowerCase();
                    const txt = (b.innerText || '').trim().toLowerCase();
                    if (aria.includes('attach') || aria.includes('upload') || aria.includes('mic') || aria.includes('voice') || aria.includes('model') || aria.includes('添付') || aria.includes('音声')) return -1;
                    if (tid.includes('send') || aria.includes('send') || aria.includes('送信') || title.includes('send') || title.includes('送信')) return 10;
                    if (txt === '送信' || txt === 'send') return 9;
                    if (typ === 'submit') return 8;
                    if (b.querySelector('svg')) return 3;
                    return 0;
                };
                let best = null;
                let bestScore = 0;
                for (const b of btns) {
                    if (!isEnabledVis(b)) continue;
                    const sc = scoreBtn(b);
                    if (sc > bestScore) {
                        bestScore = sc;
                        best = b;
                    }
                }
                if (best) {
                    best.click();
                    return true;
                }
                return false;
            }"""
            for _ in range(10):
                try:
                    if input_loc.evaluate(js_click_send):
                        return True
                except Exception:
                    pass
                time.sleep(0.1)
            return False

        sent = _click_send_btn()
        if not sent:
            try:
                input_loc.press("Enter")
                sent = True
            except Exception:
                page_obj.keyboard.press("Enter")

        # 送信が本当に受理されたか確認（入力欄がクリアされない場合は再送信）
        for chk_idx in range(6):
            time.sleep(0.25)
            try:
                still_has_text = input_loc.evaluate(
                    """(el) => {
                        const v = ('value' in el) ? (el.value || '') : (el.innerText || el.textContent || '');
                        return v.trim().length >= 20;
                    }"""
                )
            except Exception:
                still_has_text = False
            if not still_has_text:
                break
            if chk_idx in (2, 4):
                if not _click_send_btn():
                    try:
                        input_loc.press("Control+Enter" if chk_idx == 4 else "Enter")
                    except Exception:
                        page_obj.keyboard.press("Enter")

    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp(f"http://127.0.0.1:{port}")
        try:
            if not browser.contexts:
                raise RuntimeError("AI専用ウィンドウのコンテキストが見つかりません。")
            context = browser.contexts[0]

            if engine == "chrome_builtin":
                page = context.pages[0] if context.pages else context.new_page()
                js_builtin = """
                async (promptText) => {
                    const lm = (window.LanguageModel || (window.ai && window.ai.languageModel));
                    if (!lm || typeof lm.create !== 'function') {
                        throw new Error('Chrome built-in Prompt API (LanguageModel) がこのChromeで有効化されていません。');
                    }
                    const session = await lm.create();
                    const out = await session.prompt(promptText);
                    if (session.destroy) { try { session.destroy(); } catch {} }
                    return out;
                }
                """
                res = page.evaluate(js_builtin, combined_prompt)
                cleaned = clean_generated_post(res)
                if not cleaned:
                    raise RuntimeError("chrome_builtin から空の結果が返りました。")
                return cleaned

            host_kw = target_url.split("//")[-1].split("/")[0].lower()
            max_web_attempts = 2 if engine in ("duckai", "talkai", "deepai") else 1

            last_err: Exception | None = None
            for web_try in range(max_web_attempts):
                if os.path.exists(stop_flag_path):
                    raise RuntimeError("停止指示によりAI生成を中断しました。")

                page = None
                for pg in context.pages:
                    try:
                        if host_kw and host_kw in (pg.url or "").lower():
                            page = pg
                            break
                    except Exception:
                        pass

                reused_existing = False
                if page is None:
                    page = context.new_page()
                elif web_try > 0:
                    # リトライ時は古いページを閉じて新規タブでクリーンに開き直す
                    old_page = page
                    page = context.new_page()
                    try:
                        old_page.close()
                    except Exception:
                        pass
                else:
                    reused_existing = True
                    try:
                        page.bring_to_front()
                    except Exception:
                        pass

                try:
                    if reused_existing:
                        _dismiss_nologin_intro_dialogs(page)
                        # すでに会話中またはエラー画面なら New Chat か再遷移でリセットする
                        has_old_content = False
                        try:
                            has_old_content = bool(page.evaluate(
                                "() => ((document.querySelector('main') || document.body).innerText || '').length > 400"
                            ))
                        except Exception:
                            has_old_content = True
                        if has_old_content:
                            clicked_nc = _try_click_new_chat(page)
                            if clicked_nc:
                                time.sleep(0.55)
                                try:
                                    still_old = bool(page.evaluate(
                                        "() => ((document.querySelector('main') || document.body).innerText || '').length > 400"
                                    ))
                                except Exception:
                                    still_old = True
                                if still_old or _find_visible_input(page) is None:
                                    page.goto(target_url, wait_until="domcontentloaded", timeout=35000)
                            else:
                                page.goto(target_url, wait_until="domcontentloaded", timeout=35000)
                        elif _find_visible_input(page) is None:
                            page.goto(target_url, wait_until="domcontentloaded", timeout=35000)
                    else:
                        page.goto(target_url, wait_until="domcontentloaded", timeout=35000)

                    _dismiss_nologin_intro_dialogs(page)
                    input_loc = None
                    ready_deadline = time.time() + 10.0
                    dismissed_retry = False
                    while time.time() < ready_deadline:
                        if os.path.exists(stop_flag_path):
                            raise RuntimeError("停止指示によりAI生成を中断しました。")
                        input_loc = _find_visible_input(page)
                        if input_loc is not None:
                            break
                        if not dismissed_retry and time.time() + 8.0 < ready_deadline:
                            _dismiss_nologin_intro_dialogs(page)
                            dismissed_retry = True
                        time.sleep(0.15)

                    if input_loc is None:
                        raise RuntimeError(f"AI専用ウィンドウ上の入力欄が見つかりません ({target_url})。")

                    try:
                        before_body = page.evaluate("() => (document.querySelector('main') || document.body).innerText || ''") or ""
                    except Exception:
                        before_body = ""
                    before_probe = _probe_web_ai_state(
                        page, before_body=before_body, sent_prompt=combined_prompt, prompt_anchor=prompt_anchor
                    )
                    before_text = before_probe.get("text", "")
                    before_action_cnt = int(before_probe.get("footer_action_count") or 0)

                    _fill_and_submit(page, input_loc)

                    send_ts = time.time()
                    deadline = send_ts + 120
                    no_output_abort_sec = 22.0 if web_try == 0 and max_web_attempts > 1 else 36.0
                    saw_busy_or_search = False
                    last_probe_generating = False
                    stable_text = ""
                    last_seen = ""
                    last_change_ts = send_ts
                    while time.time() < deadline:
                        if os.path.exists(stop_flag_path):
                            raise RuntimeError("停止指示によりAI生成を中断しました。")
                        time.sleep(0.3)
                        probe = _probe_web_ai_state(
                            page,
                            before_body=before_body,
                            sent_prompt=combined_prompt,
                            prompt_anchor=prompt_anchor,
                        )
                        err_banner = probe.get("error_banner", "")
                        cur = probe.get("text", "")
                        searching = bool(probe.get("searching"))
                        generating = bool(probe.get("generating")) or searching
                        last_probe_generating = generating
                        if generating or searching:
                            saw_busy_or_search = True

                        if err_banner and not cur and not generating:
                            raise RuntimeError(f"Web AIエラー検知: {err_banner}")

                        # Web検索中や思考中のメッセージのみ表示されている場合は、出力完了前として待機継続
                        is_partial_status = (
                            not cur
                            or cur == before_text
                            or _is_loading_status_line(cur)
                            or is_search_or_loading_output(cur)
                        )
                        if not is_partial_status:
                            cur_chk = clean_generated_post(cur)
                            if not cur_chk or is_search_or_loading_output(cur_chk):
                                is_partial_status = True
                            elif is_ai_refusal_response(cur_chk):
                                if logger:
                                    logger.warning(f"🚫 [AI生成拒否即検知] {engine}: {cur_chk[:80]}")
                                raise AIRefusalError(f"{engine} が生成を拒否しました（ポリシー制限）: {cur_chk[:80]}")

                        if not is_partial_status:
                            action_cnt = int(probe.get("footer_action_count") or 0)
                            if cur != last_seen:
                                last_seen = cur
                                last_change_ts = time.time()
                            elif generating or searching:
                                last_change_ts = time.time()
                            else:
                                unchanged_sec = time.time() - last_change_ts
                                has_end_punct = cur[-1] in "。！？.!?\n」』）)"
                                looks_complete = (len(cur) >= 20) and has_end_punct
                                ready_candidate = False
                                if action_cnt > before_action_cnt and (len(cur) >= 16 or has_end_punct) and unchanged_sec >= 1.0:
                                    ready_candidate = True
                                else:
                                    min_wait = 3.5 if looks_complete else 6.0
                                    if unchanged_sec >= min_wait:
                                        ready_candidate = True

                                if ready_candidate:
                                    time.sleep(0.55)
                                    confirm = _probe_web_ai_state(
                                        page,
                                        before_body=before_body,
                                        sent_prompt=combined_prompt,
                                        prompt_anchor=prompt_anchor,
                                    )
                                    c_txt = confirm.get("text", "")
                                    c_search = bool(confirm.get("searching"))
                                    c_gen = bool(confirm.get("generating")) or c_search
                                    c_chk = clean_generated_post(c_txt) if c_txt else ""
                                    if c_chk and is_ai_refusal_response(c_chk):
                                        if logger:
                                            logger.warning(f"🚫 [AI生成拒否即検知] {engine}: {c_chk[:80]}")
                                        raise AIRefusalError(f"{engine} が生成を拒否しました（ポリシー制限）: {c_chk[:80]}")
                                    if not c_gen and c_txt == cur and c_chk and not is_search_or_loading_output(c_chk):
                                        stable_text = c_txt
                                        break
                                    if c_txt and c_txt != cur and not is_search_or_loading_output(c_txt):
                                        last_seen = c_txt
                                    last_change_ts = time.time()
                        else:
                            last_change_ts = time.time()
                            if not generating and not searching and not saw_busy_or_search and (time.time() - send_ts) >= no_output_abort_sec:
                                raise RuntimeError(f"AI専用ウィンドウ ({engine}) から応答開始がありませんでした。")

                    if not stable_text:
                        if last_probe_generating:
                            raise RuntimeError(f"AI専用ウィンドウ ({engine}) がWeb検索・生成中のままタイムアウトしました。")
                        if last_seen and last_seen != before_text and not is_search_or_loading_output(last_seen):
                            stable_text = last_seen

                    cleaned = clean_generated_post(stable_text)
                    if not cleaned or _contains_prompt_leak(cleaned) or is_search_or_loading_output(cleaned):
                        if logger:
                            logger.warning(f"⚠️ [AI窓抽出未完了/空] {engine}: stable={len(stable_text)}, last_seen={len(last_seen)}, before={len(before_text)}")
                        raise RuntimeError(f"AI専用ウィンドウ ({engine}) の回答出力を確認できませんでした（検索中または未完了）。")
                    if is_ai_refusal_response(cleaned):
                        if logger:
                            logger.warning(f"🚫 [AI生成拒否検知] {engine}: {cleaned[:80]}")
                        raise AIRefusalError(f"{engine} が生成を拒否しました（ポリシー制限）: {cleaned[:80]}", engine=engine, output_preview=cleaned)
                    if logger:
                        logger.info(f"📥 [AI窓抽出] {engine}: {len(cleaned)}文字 -> {cleaned[:60]}...")
                    return cleaned
                except Exception as exc:
                    last_err = exc
                    if isinstance(exc, AISkipError) or os.path.exists(stop_flag_path):
                        raise
                    if web_try + 1 < max_web_attempts:
                        if logger:
                            logger.info(f"🔄 [{engine}] 新しいタブで1回再試行します ({exc})")
                        continue
                    raise

            if last_err:
                raise last_err
            raise RuntimeError(f"AI専用ウィンドウ ({engine}) から回答を取得できませんでした。")
        finally:
            try:
                browser.close()
            except Exception:
                pass


def _generate_via_fixed_ai_window(
    engine: str,
    custom_url: str,
    sys_prompt: str,
    user_prompt: str,
    app_dir: str | None = None,
    port: int = AI_WINDOW_CDP_PORT,
    logger=None,
) -> str:
    """
    AI専用固定Chromeウィンドウ (browser_sessions/_AI_DEDICATED_WINDOW, port 9333)
    へCDP接続し、他アカウントのウィンドウと一切干渉せずに生成する。
    メイン側で sync_playwright() が動いていても asyncio ループ衝突が起きないよう専用スレッドで実行する。
    """
    result_box: list[str] = []
    err_box: list[BaseException] = []

    def _runner():
        try:
            out = _generate_via_fixed_ai_window_impl(
                engine=engine,
                custom_url=custom_url,
                sys_prompt=sys_prompt,
                user_prompt=user_prompt,
                app_dir=app_dir,
                port=port,
                logger=logger,
            )
            result_box.append(out)
        except BaseException as exc:
            err_box.append(exc)

    th = threading.Thread(target=_runner, daemon=True)
    th.start()
    th.join(timeout=120)
    if th.is_alive():
        raise RuntimeError(f"AI専用ウィンドウ ({engine}) の処理がタイムアウトしました。")
    if err_box:
        raise err_box[0]
    if not result_box:
        raise RuntimeError(f"AI専用ウィンドウ ({engine}) から結果を取得できませんでした。")
    return result_box[0]


def _call_single_engine(
    engine: str,
    model: str,
    api_key_or_url: str,
    use_ai_window: bool,
    sys_prompt: str,
    user_prompt: str,
    app_dir: str | None = None,
    logger=None,
) -> str:
    eng = engine.strip().lower()
    explicit_key, custom_url = parse_api_key_and_url(api_key_or_url)
    api_key = _resolve_api_key(eng, explicit_key)
    chosen_model = model.strip() or DEFAULT_MODELS.get(eng, "")

    if eng == "chrome_builtin":
        if not use_ai_window:
            raise RuntimeError("chrome_builtin は AI専用ウィンドウ連携=1 が必要です。")
        return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)

    # Local engines always go through HTTP
    if eng == "ollama":
        return _call_ollama_api(custom_url, model.strip(), sys_prompt, user_prompt)
    if eng == "lmstudio":
        return _call_lmstudio_api(custom_url, api_key, model.strip(), sys_prompt, user_prompt)

    # Explicit API-first endpoints when API key exists
    if eng == "groq":
        if not api_key and use_ai_window:
            return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)
        if not api_key:
            raise RuntimeError("groq の APIキーが未設定です。")
        return _call_openai_compatible(
            custom_url or "https://api.groq.com/openai/v1/chat/completions",
            api_key, chosen_model, sys_prompt, user_prompt
        )

    if eng == "gemini":
        if api_key:
            try:
                return _call_gemini_api(api_key, custom_url, chosen_model, sys_prompt, user_prompt)
            except AISkipError:
                raise
            except Exception as gem_err:
                if use_ai_window:
                    if logger:
                        logger.warning(f"⚠️ Gemini APIエラー ({gem_err}) -> AI専用ウィンドウのGemini Web版へ自動フォールバックします")
                    return _generate_via_fixed_ai_window("gemini", custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)
                raise
        if use_ai_window:
            return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)
        raise RuntimeError("gemini の APIキーが未設定です（または AI専用ウィンドウ連携=1 にしてください）。")

    if eng == "openrouter":
        if not api_key and use_ai_window:
            return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)
        if not api_key:
            raise RuntimeError("openrouter の APIキーが未設定です。")
        return _call_openai_compatible(
            custom_url or "https://openrouter.ai/api/v1/chat/completions",
            api_key, chosen_model, sys_prompt, user_prompt,
            extra_headers={"HTTP-Referer": "https://xautopost.local", "X-Title": "XAutoPost"}
        )

    if eng == "claude":
        if api_key:
            return _call_claude_api(api_key, custom_url, chosen_model, sys_prompt, user_prompt)
        if use_ai_window:
            return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)
        raise RuntimeError("claude の APIキーが未設定です（または AI専用ウィンドウ連携=1 にしてください）。")

    openai_endpoints = {
        "chatgpt": "https://api.openai.com/v1/chat/completions",
        "qwen": "https://dashscope-intl.aliyuncs.com/compatible-mode/v1/chat/completions",
        "mistral": "https://api.mistral.ai/v1/chat/completions",
        "grok": "https://api.x.ai/v1/chat/completions",
        "deepseek": "https://api.deepseek.com/chat/completions",
        "perplexity": "https://api.perplexity.ai/chat/completions",
        "venice": "https://api.venice.ai/api/v1/chat/completions",
    }
    if eng in openai_endpoints:
        if api_key:
            return _call_openai_compatible(custom_url or openai_endpoints[eng], api_key, chosen_model, sys_prompt, user_prompt)
        if use_ai_window:
            return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)
        raise RuntimeError(f"{eng} の APIキーが未設定です（または AI専用ウィンドウ連携=1 にしてください）。")

    if eng == "duckai":
        if use_ai_window:
            return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)
        return _call_duckai_http(chosen_model, sys_prompt, user_prompt)

    if eng == "deepai":
        if api_key or not use_ai_window:
            return _call_deepai_http(api_key, custom_url, sys_prompt, user_prompt)
        return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)

    if eng == "pollinations":
        return _call_pollinations_http(api_key, custom_url, chosen_model, sys_prompt, user_prompt)

    if eng == "plai":
        if custom_url and api_key:
            return _call_openai_compatible(custom_url, api_key, chosen_model, sys_prompt, user_prompt)
        if use_ai_window:
            return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)
        raise RuntimeError("plai は AI専用ウィンドウ連携=1 が必要です。")

    if eng in ("talkai", "copilot"):
        if custom_url and api_key and eng == "copilot":
            return _call_openai_compatible(custom_url, api_key, chosen_model, sys_prompt, user_prompt)
        if use_ai_window:
            return _generate_via_fixed_ai_window(eng, custom_url, sys_prompt, user_prompt, app_dir=app_dir, logger=logger)
        raise RuntimeError(f"{eng} は AI専用ウィンドウ連携=1 が必要です。")

    raise RuntimeError(f"未対応のAIエンジンです: {engine}")


def _split_csv_tokens(raw_val: str, keep_empty: bool = False) -> list[str]:
    if raw_val is None:
        return []
    parts = [p.strip() for p in re.split(r'[,、;；\n]+', str(raw_val))]
    return parts if keep_empty else [p for p in parts if p]


def _detect_engine_from_key_hint(token: str) -> str | None:
    s = str(token or "").strip()
    if not s:
        return None
    if s.startswith("gsk_"):
        return "groq"
    if s.startswith("AIza"):
        return "gemini"
    if s.startswith("sk-ant-"):
        return "claude"
    if s.startswith("sk-or-"):
        return "openrouter"
    if s.startswith("sk-proj-"):
        return "chatgpt"
    if s.startswith("xai-"):
        return "grok"
    if s.startswith("pplx-"):
        return "perplexity"
    low = s.lower()
    if "11434" in low:
        return "ollama"
    if "1234" in low:
        return "lmstudio"
    if "pollinations.ai" in low:
        return "pollinations"
    if "plai.chat" in low:
        return "plai"
    return None


def _parse_named_or_positional(raw_val: str, keep_empty_positional: bool = False) -> tuple[dict[str, list[str]], list[str]]:
    """
    カンマ区切り入力を「エンジン名付き指定 (groq=... / groq:...)」と「順番指定リスト」に分離する。
    http:// や https:// などのURLや OpenRouterの :free スラッグを壊さないよう、
    接頭辞が ALL_RECOGNIZED_ENGINES に完全一致する場合のみエンジン名指定として扱う。
    """
    named: dict[str, list[str]] = {}
    positional: list[str] = []
    tokens = _split_csv_tokens(raw_val, keep_empty=keep_empty_positional)
    for tok in tokens:
        if not tok:
            positional.append("")
            continue
        matched_eng = None
        matched_val = tok
        if "=" in tok:
            left, right = tok.split("=", 1)
            if left.strip().lower() in ALL_RECOGNIZED_ENGINES:
                matched_eng = left.strip().lower()
                matched_val = right.strip()
        elif ":" in tok:
            left, right = tok.split(":", 1)
            if left.strip().lower() in ALL_RECOGNIZED_ENGINES:
                matched_eng = left.strip().lower()
                matched_val = right.strip()
        if matched_eng:
            named.setdefault(matched_eng, []).append(matched_val)
        else:
            positional.append(tok)
    return named, positional


def _parse_engine_list(raw_engine: str) -> list[str]:
    out = []
    for tok in _split_csv_tokens(raw_engine):
        eng = tok.lower()
        if eng in ALL_RECOGNIZED_ENGINES and eng not in out:
            out.append(eng)
    # エンジン空欄時はグループ①（ログイン・API不要 7種）を順番通りに設定
    return out or list(NO_LOGIN_AI_ENGINES)


def _has_configured_api_for_engine(
    eng: str,
    named_apis: dict[str, list[str]],
    pos_apis: list[str],
) -> bool:
    if eng in named_apis and any(str(v or "").strip() for v in named_apis[eng]):
        return True
    if any(_detect_engine_from_key_hint(k) == eng for k in pos_apis):
        return True
    if _resolve_api_key(eng, ""):
        return True
    return False


def parse_fallback_candidates(
    fallback_spec: str,
    primary_engine: str,
    api_key_or_url: str,
    use_ai_window: bool,
) -> list[tuple[str, str]]:
    """
    AIフォールバック候補文字列を [(engine, model_override), ...] に解決する。
      - off / none / なし / 0 / 無効 -> [] (切替なし)
      - 空欄 -> 自動切替候補リスト（グループ① 7種 ➔ グループ② 13種のうち条件合致のみ）
        ① ログイン・API不要グループ(7種):
           duckai ➔ gemini ➔ venice ➔ plai ➔ deepai ➔ copilot ➔ pollinations
        ② その他(13種 / APIキー設定済み・ローカル起動中・開いているタブのみ):
           groq ➔ gemini ➔ chatgpt ➔ grok ➔ claude ➔ perplexity ➔ deepseek ➔
           qwen ➔ mistral ➔ openrouter ➔ ollama ➔ lmstudio ➔ chrome_builtin
      - 'duckai, gemini, venice' -> 指定順リスト
    """
    raw = str(fallback_spec or "").strip()
    low = raw.lower()
    if low in ("off", "none", "なし", "0", "false", "無効", "切替なし"):
        return []

    primary_set = set(_parse_engine_list(primary_engine))
    if raw:
        items = []
        for t in _split_csv_tokens(raw):
            if "=" in t:
                e_part, m_part = t.split("=", 1)
                e_part = e_part.strip().lower()
                if e_part in ALL_RECOGNIZED_ENGINES:
                    items.append((e_part, m_part.strip()))
                    continue
            if ":" in t:
                e_part, m_part = t.split(":", 1)
                e_part = e_part.strip().lower()
                if e_part in ALL_RECOGNIZED_ENGINES:
                    items.append((e_part, m_part.strip()))
                    continue
            e_part = t.lower()
            if e_part in ALL_RECOGNIZED_ENGINES:
                items.append((e_part, ""))
        return items

    candidates: list[tuple[str, str]] = []
    added_engines: set[str] = set(primary_set)
    named_apis, pos_apis = _parse_named_or_positional(api_key_or_url)

    # ① ログイン・API不要グループ（常時候補 7種）
    for eng in NO_LOGIN_AI_ENGINES:
        if eng in added_engines:
            continue
        has_api = _has_configured_api_for_engine(eng, named_apis, pos_apis)
        if eng in ("duckai", "deepai", "pollinations"):
            candidates.append((eng, ""))
            added_engines.add(eng)
        elif eng in ("gemini", "venice", "plai", "copilot"):
            if use_ai_window or has_api:
                candidates.append((eng, ""))
                added_engines.add(eng)

    # ② その他グループ（APIキー設定済み / ローカル起動中 / 開いているタブのみ対象・13種）
    open_urls = _get_open_ai_window_urls() if use_ai_window else []
    ai_win_alive = bool(open_urls) or (use_ai_window and is_ai_window_alive())

    for eng in CONDITIONAL_AI_ENGINES:
        if eng in added_engines:
            continue
        if eng in ("ollama", "lmstudio"):
            custom_u = ""
            if eng in named_apis and named_apis[eng]:
                _, custom_u = parse_api_key_and_url(named_apis[eng][0])
            else:
                for k in pos_apis:
                    if _detect_engine_from_key_hint(k) == eng:
                        _, custom_u = parse_api_key_and_url(k)
                        break
            if (eng in named_apis) or _is_local_llm_running(eng, custom_u):
                candidates.append((eng, ""))
                added_engines.add(eng)
            continue

        if eng == "chrome_builtin":
            if use_ai_window and ai_win_alive:
                candidates.append((eng, ""))
                added_engines.add(eng)
            continue

        has_api = _has_configured_api_for_engine(eng, named_apis, pos_apis)
        has_open_tab = bool(use_ai_window and _is_engine_tab_open(eng, open_urls))
        if has_api or has_open_tab:
            candidates.append((eng, ""))
            added_engines.add(eng)

    return candidates


def _build_attempt_plan(
    primary_engine_raw: str,
    model_raw: str,
    fallback_spec: str,
    api_key_or_url_raw: str,
    use_ai_window: bool,
) -> list[tuple[str, str, str]]:
    """
    カンマ区切りで複数指定されたエンジン・モデル・APIキー/URLおよびフォールバック候補を統合し、
    [(engine, model, api_or_url), ...] の実行順序リストを返す（① ➔ ② 順）。
    """
    primary_engines = _parse_engine_list(primary_engine_raw)
    named_models, pos_models = _parse_named_or_positional(model_raw, keep_empty_positional=True)
    named_apis, pos_apis = _parse_named_or_positional(api_key_or_url_raw, keep_empty_positional=True)

    fb_low = str(fallback_spec or "").strip().lower()
    fallback_disabled = fb_low in ("off", "none", "なし", "0", "false", "無効", "切替なし")
    explicit_fallbacks: list[tuple[str, str]] = []
    if str(fallback_spec or "").strip() and not fallback_disabled:
        explicit_fallbacks = parse_fallback_candidates(fallback_spec, primary_engine_raw, api_key_or_url_raw, use_ai_window)

    def _pick_api_for_slot(eng: str, slot_idx: int) -> list[str]:
        if eng in named_apis and named_apis[eng]:
            return named_apis[eng]
        hint_matches = [k for k in pos_apis if k and _detect_engine_from_key_hint(k) == eng]
        if hint_matches:
            return hint_matches
        if slot_idx < len(pos_apis) and pos_apis[slot_idx]:
            cand_k = pos_apis[slot_idx]
            hint = _detect_engine_from_key_hint(cand_k)
            if hint is None or hint == eng:
                return [cand_k]
        if slot_idx == 0 and len(pos_apis) == 1 and pos_apis[0]:
            cand_k = pos_apis[0]
            hint = _detect_engine_from_key_hint(cand_k)
            if hint is None or hint == eng:
                return [cand_k]
        return [""]

    def _pick_model_for_slot(eng: str, slot_idx: int) -> list[str]:
        if eng in named_models and named_models[eng]:
            return named_models[eng]
        if slot_idx < len(pos_models):
            return [pos_models[slot_idx]]
        return [""]

    plan: list[tuple[str, str, str]] = []

    def _add_attempt(eng: str, mdl: str, api: str):
        item = (eng, mdl.strip(), api.strip())
        if item not in plan:
            plan.append(item)

    if len(primary_engines) == 1 and not explicit_fallbacks:
        eng0 = primary_engines[0]
        mdls = named_models.get(eng0) or [m for m in pos_models if m] or [""]
        apis = named_apis.get(eng0) or [k for k in pos_apis if k and (_detect_engine_from_key_hint(k) in (None, eng0))] or _pick_api_for_slot(eng0, 0)
        for m in mdls:
            for a in apis:
                _add_attempt(eng0, m, a)
    else:
        for idx, eng in enumerate(primary_engines):
            mdls = _pick_model_for_slot(eng, idx)
            apis = _pick_api_for_slot(eng, idx)
            for m in mdls:
                for a in apis:
                    _add_attempt(eng, m, a)

        base_offset = len(primary_engines)
        for j, (fb_eng, fb_mdl) in enumerate(explicit_fallbacks):
            slot = base_offset + j
            apis = _pick_api_for_slot(fb_eng, slot)
            mdl_val = fb_mdl or (_pick_model_for_slot(fb_eng, slot)[0])
            for a in apis:
                _add_attempt(fb_eng, mdl_val, a)

    # 自動フォールバック追加（off でない限り、グループ① ➔ グループ② の残余候補を順番に追加）
    if not fallback_disabled:
        used_engines = {e for e, _, _ in plan}
        auto_tail = parse_fallback_candidates("", ",".join(used_engines), api_key_or_url_raw, use_ai_window)
        for fb_eng, fb_mdl in auto_tail:
            apis = _pick_api_for_slot(fb_eng, len(plan))
            mdl_val = fb_mdl or (named_models.get(fb_eng, [""])[0])
            for a in apis:
                _add_attempt(fb_eng, mdl_val, a)

    return plan


def generate_ai_post(
    prompt_instruction: str,
    ai_settings: dict,
    account_name: str = "",
    clean_id: str = "",
    app_dir: str | None = None,
    logger=None,
    selected_hashtag: str | None = None,
    sheet_name: str = "",
    selected_theme_item: str | None = None,
) -> tuple[str, str]:
    """
    設定されたAIエンジン（①グループ ➔ ②グループ）を使ってXポストを1件生成する。
    ポリシー拒否・NG語句検出・未生成時は同一AIへの再試行（既定ON・3回）を行い、
    それでも改善しない場合は次候補へ移行し、全滅時は AISkipError を送出する。
    戻り値: (generated_text, used_engine)
    """
    primary_engine_raw = str(ai_settings.get("ai_engine") or "duckai").strip()
    model_raw = str(ai_settings.get("ai_model") or "").strip()
    fallback_spec = str(ai_settings.get("ai_fallback") or "").strip()
    raw_win = str(ai_settings.get("ai_window_link") if ai_settings.get("ai_window_link") is not None else "1").strip().lower()
    use_ai_window = raw_win not in ("0", "off", "false", "無効", "no")
    api_key_or_url_raw = str(ai_settings.get("ai_api_or_url") or "").strip()
    memo = str(ai_settings.get("memo") or "").strip()

    ng_words_raw = str(ai_settings.get("ai_ng_words") or "").strip()
    raw_retry_en = str(ai_settings.get("ai_same_retry_enabled") if ai_settings.get("ai_same_retry_enabled") is not None else "1").strip().lower()
    same_retry_enabled = raw_retry_en not in ("0", "off", "false", "無効", "no")
    try:
        raw_cnt = int(float(str(ai_settings.get("ai_same_retry_count") or "3").strip()))
    except Exception:
        raw_cnt = 3
    max_same_tries = max(1, min(10, raw_cnt)) if same_retry_enabled else 1

    resolved_tag = ""
    if selected_hashtag is not None:
        parsed = parse_ai_hashtags(selected_hashtag)
        resolved_tag = parsed[0] if parsed else ""
    else:
        raw_tags = str(ai_settings.get("ai_hashtags") or "").strip()
        if raw_tags:
            sk = f"{clean_id or 'default'}::{sheet_name or 'AIポスト'}"
            resolved_tag, _, _, _ = get_next_ai_hashtag(raw_tags, state_key=sk, app_dir=app_dir, advance=False)

    resolved_theme_item = str(selected_theme_item or "").strip()
    if selected_theme_item is None and not is_explicit_theme_row(prompt_instruction):
        theme_box_raw = str(ai_settings.get("ai_post_theme") or "").strip()
        cond_box_raw = str(ai_settings.get("ai_post_conditions") or "").strip()
        box_src = theme_box_raw if extract_theme_candidates(theme_box_raw) else (
            cond_box_raw if extract_theme_candidates(cond_box_raw) else ""
        )
        if box_src:
            sk_t = f"{clean_id or 'default'}::{sheet_name or 'AIポスト'}"
            resolved_theme_item, _, _, _ = get_next_ai_theme_from_box(
                box_src, state_key=sk_t, app_dir=app_dir, advance=False
            )

    sys_prompt, user_prompt = build_tweet_generation_prompts(
        prompt_instruction=prompt_instruction,
        ai_settings=ai_settings,
        memo=memo,
        selected_hashtag=resolved_tag,
        selected_theme_item=resolved_theme_item,
    )

    attempts = _build_attempt_plan(
        primary_engine_raw=primary_engine_raw,
        model_raw=model_raw,
        fallback_spec=fallback_spec,
        api_key_or_url_raw=api_key_or_url_raw,
        use_ai_window=use_ai_window,
    )

    stop_flag_path = os.path.join(app_dir or get_app_dir(), "stop_bot.flag")
    errors: list[str] = []
    last_skip_exc: AISkipError | None = None
    attempt_idx = 0
    remaining = list(attempts)
    while remaining:
        eng, mdl, api_item = remaining.pop(0)
        if os.path.exists(stop_flag_path):
            raise RuntimeError("停止指示によりAI生成を中断しました。")

        tag = "メイン" if attempt_idx == 0 else f"自動フォールバック#{attempt_idx}"
        attempt_idx += 1

        engine_last_err: Exception | None = None
        for same_try in range(1, max_same_tries + 1):
            if os.path.exists(stop_flag_path):
                raise RuntimeError("停止指示によりAI生成を中断しました。")
            try:
                if logger:
                    retry_lbl = f" [同一AI {same_try}/{max_same_tries}回目]" if max_same_tries > 1 else ""
                    logger.info(
                        f"🤖 [AI生成/{tag}]{retry_lbl} エンジン={eng} / モデル={mdl or '既定自動'} / AI専用窓={'ON' if use_ai_window else 'OFF'}"
                    )
                txt = _call_single_engine(
                    eng, mdl, api_item, use_ai_window, sys_prompt, user_prompt, app_dir=app_dir, logger=logger
                )
                if not txt or not txt.strip():
                    raise RuntimeError(f"{eng} から空の応答が返りました。")
                if is_search_or_loading_output(txt):
                    raise RuntimeError(f"{eng} がWeb検索・生成中の状態のため出力完了を確認できませんでした: {txt[:60]}")
                if is_ai_refusal_response(txt):
                    raise AIRefusalError(
                        f"{eng} が生成を拒否しました（ポリシー制限）: {txt[:80]}",
                        engine=eng,
                        output_preview=txt,
                    )
                matched_ngs = find_ng_words_in_text(txt, ng_words_raw)
                if matched_ngs:
                    raise AINGWordError(
                        f"{eng} の出力にNG語句が含まれました ({', '.join(matched_ngs)}): {txt[:80]}",
                        matched_ng_words=matched_ngs,
                        engine=eng,
                        output_preview=txt,
                    )

                final_txt = apply_hashtag_to_post(txt, resolved_tag) if resolved_tag else txt
                if ng_words_raw:
                    final_ngs = find_ng_words_in_text(final_txt, ng_words_raw)
                    if final_ngs:
                        raise AINGWordError(
                            f"{eng} の出力にNG語句が含まれました ({', '.join(final_ngs)}): {final_txt[:80]}",
                            matched_ng_words=final_ngs,
                            engine=eng,
                            output_preview=final_txt,
                        )
                if clean_id:
                    save_ai_history_entry(clean_id, final_txt, eng, app_dir=app_dir)
                return final_txt, eng
            except Exception as e:
                if os.path.exists(stop_flag_path):
                    raise RuntimeError("停止指示によりAI生成を中断しました。") from e
                engine_last_err = e
                if isinstance(e, AISkipError):
                    last_skip_exc = e

                msg_low = str(e).lower()
                is_config_err = any(
                    kw in msg_low
                    for kw in ("apiキーが未設定", "ai専用ウィンドウ連携=1 が必要", "未対応のaiエンジン")
                )
                if is_config_err:
                    break

                if same_try < max_same_tries:
                    if logger:
                        logger.warning(f"🔁 [同一AIリトライ {same_try}/{max_same_tries}] {eng}: {e} -> 同じAIへ再試行します")
                    time.sleep(1.0)
                    continue

        if engine_last_err is not None:
            err_msg = f"{eng}: {engine_last_err}"
            errors.append(err_msg)
            if logger:
                if remaining:
                    logger.warning(f"⚠️ AI生成失敗 ({err_msg}) -> 次のAI候補へ自動切替します")
                else:
                    logger.warning(f"⚠️ AI生成失敗 ({err_msg})")

    if last_skip_exc is not None:
        raise last_skip_exc
    raise AISkipError(
        "すべてのAIエンジンで生成に失敗しました: " + " | ".join(errors[:5]),
        reason="generation_failed",
    )

