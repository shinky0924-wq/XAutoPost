#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AIポスト生成＆AI専用固定Chromeウィンドウ連携エンジン
====================================================
- 固定ポストとは完全に分離された「AIポスト」シート向けの投稿生成モジュール
- 18種AIエンジン対応:
  groq / gemini / duckai / venice / deepai / talkai / chatgpt / qwen /
  mistral / grok / deepseek / claude / perplexity / copilot / openrouter /
  ollama / lmstudio / chrome_builtin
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
import urllib.error
import http.cookiejar
from datetime import datetime

NO_LOGIN_AI_ENGINES = [
    "duckai",
    "talkai",
    "deepai",
    "venice",
]

SUPPORTED_AI_ENGINES = [
    "duckai",
    "talkai",
    "deepai",
    "venice",
    "groq",
    "gemini",
    "chatgpt",
    "grok",
    "claude",
    "copilot",
    "perplexity",
    "deepseek",
    "qwen",
    "mistral",
    "openrouter",
    "ollama",
    "lmstudio",
    "chrome_builtin",
]

AI_WINDOW_PROFILE_NAME = "_AI_DEDICATED_WINDOW"
AI_WINDOW_CDP_PORT = 9333

DEFAULT_MODELS = {
    "groq": "llama-3.3-70b-versatile",
    "gemini": "gemini-2.5-flash",
    "duckai": "gpt-4o-mini",
    "venice": "venice-uncensored",
    "deepai": "standard",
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
    "deepai": ["DEEPAI_API_KEY"],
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
    "deepai": "https://deepai.org/chat",
    "talkai": "https://talkai.info/ja/",
    "groq": "https://console.groq.com/playground",
    "openrouter": "https://openrouter.ai/chat",
    "chrome_builtin": "about:blank",
}

WEB_ONLY_OR_WEB_FIRST_ENGINES = {
    "duckai",
    "venice",
    "deepai",
    "talkai",
    "copilot",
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


FIXED_AI_SYSTEM_PROMPT = (
    "以下の内容を確認したうえで、設定されたキャラ・指示に沿った魅力的なXのポストのメッセージを作成してください。\n\n"
    "【作成方針（自動選定）】\n"
    "設定されたキャラ・指示に沿った切り口を内部で3パターン（共感・補足・視点の共有など）検討し、対象の投稿に最も自然で噛み合っている1つだけを選んでください。\n"
    " ※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つのポストの本文のみを出力してください。"
)


def build_tweet_generation_prompts(
    prompt_instruction: str = "",
    ai_settings: dict | None = None,
    memo: str = "",
) -> tuple[str, str]:
    """
    固定プロンプトをシステムプロンプトとし、AIが認識しやすい順番で
    【キャラ設定】→【自店の強み・アピールポイント（USP）】→【ターゲット層】→【投稿テーマ（切り口）】→
    【プロンプト】→【具体的なCTA（行動喚起）】→【口調・文体ルール】→【お手本サンプル】→【NGルール】→【出力ルール】
    を組み立てて返す。不要な自動付加文（日時・アカウント名・直近履歴等）は含めない。
    """
    st = ai_settings or {}

    base_prompt = str(st.get("ai_main_prompt") or "").strip()
    row_prompt = str(prompt_instruction or "").strip()
    if base_prompt and row_prompt and row_prompt != base_prompt:
        combined_prompt = f"{base_prompt}\n\n{row_prompt}"
    else:
        combined_prompt = row_prompt or base_prompt or str(st.get("memo") or memo or "").strip()

    ordered_fields = [
        ("キャラ設定", str(st.get("ai_persona") or "").strip()),
        ("自店の強み・アピールポイント（USP）", str(st.get("ai_usp") or "").strip()),
        ("ターゲット層", str(st.get("ai_target_audience") or "").strip()),
        ("投稿テーマ（切り口）", str(st.get("ai_post_theme") or "").strip()),
        ("プロンプト", combined_prompt),
        ("具体的なCTA（行動喚起）", str(st.get("ai_post_goal") or "").strip()),
        ("口調・文体ルール", str(st.get("ai_tone_rules") or "").strip()),
        ("お手本サンプル", str(st.get("ai_examples") or "").strip()),
        ("NGルール", str(st.get("ai_ng_rules") or "").strip()),
        ("出力ルール", str(st.get("ai_output_rules") or "").strip()),
    ]

    user_blocks = [f"【{label}】\n{val}" for label, val in ordered_fields if val]
    if not user_blocks:
        user_blocks = ["【プロンプト】\n魅力的なXのポストの本文を1件作成してください。"]

    return FIXED_AI_SYSTEM_PROMPT, "\n\n".join(user_blocks)


def clean_generated_post(raw_text: str) -> str:
    txt = str(raw_text or "").strip()
    if not txt:
        return ""
    txt = re.sub(r'^```[a-zA-Z]*\s*', '', txt)
    txt = re.sub(r'\s*```$', '', txt).strip()

    prefixes = [
        r'^(?:以下[がは].{0,25}[：:]\s*)',
        r'^(?:X(?:投稿|ポスト)?案?[：:]\s*)',
        r'^(?:ツイート案?[：:]\s*)',
        r'^(?:投稿文[：:]\s*)',
        r'^(?:Here\s+is\s+.*?:\s*)',
    ]
    for pat in prefixes:
        txt = re.sub(pat, '', txt, flags=re.IGNORECASE | re.MULTILINE).strip()

    lines = [ln.rstrip() for ln in txt.splitlines()]
    meta_line_patterns = [
        r"^(?:x|twitter|ツイッター)?(?:に|の|用)?(?:投稿(?:できる|する)?(?:文面|文章|テキスト|ポスト|形)|ポスト|ツイート)(?:案|文面|形)?(?:で|を)?(?:作成|生成|整え|まとめ|用意|仕上げ)ました[。！!]?$",
        r"^(?:上記の(?:とおり|通り|内容|文面|文章)?(?:で)?|こちらで)?(?:ポスト|投稿|ツイート)(?:文|案|メッセージ)?を?(?:作成|生成|整え|まとめ|用意|仕上げ)しました[。！!]?$",
        r"^(?:投稿(?:文|案)?|ポスト(?:文|案)?|ツイート(?:文|案)?|以下|こちら)(?:は|が)?(?:こちら|以下)(?:です|になります)[。！!]?$",
        r"^(?:かしこまりました|承知しました|承知いたしました|了解しました|わかりました)[。！!]?$",
        r"^(?:いかが(?:でしょうか|ですか)|ご(?:希望|要望)があれば.*?(?:修正|調整).*?|他(?:のパターン|案).*?)[。？?！!]?$",
    ]
    while lines:
        first_ln = lines[0].strip()
        if not first_ln or any(re.fullmatch(p, first_ln, flags=re.IGNORECASE) for p in meta_line_patterns):
            lines.pop(0)
        else:
            break
    while lines:
        last_ln = lines[-1].strip()
        if not last_ln or any(re.fullmatch(p, last_ln, flags=re.IGNORECASE) for p in meta_line_patterns):
            lines.pop()
        else:
            break
    txt = "\n".join(lines).strip()

    if (txt.startswith('"') and txt.endswith('"')) or (txt.startswith("「") and txt.endswith("」")):
        inner = txt[1:-1].strip()
        if inner and '"' not in inner:
            txt = inner

    txt = txt.strip()
    if _is_loading_status_line(txt):
        return ""
    return txt


def _call_openai_compatible(url: str, api_key: str, model: str, sys_prompt: str, user_prompt: str, extra_headers: dict | None = None) -> str:
    headers = dict(extra_headers or {})
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": sys_prompt},
            {"role": "user", "content": user_prompt},
        ],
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
    payload = {
        "systemInstruction": {"parts": [{"text": sys_prompt}]},
        "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
        "generationConfig": {"temperature": 0.85},
    }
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
    payload = {
        "model": model or DEFAULT_MODELS["claude"],
        "max_tokens": 512,
        "system": sys_prompt,
        "messages": [{"role": "user", "content": user_prompt}],
    }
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
    payload = {
        "model": chosen_model,
        "stream": False,
        "messages": [
            {"role": "system", "content": sys_prompt},
            {"role": "user", "content": user_prompt},
        ],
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
    combined = f"{sys_prompt}\n\n{user_prompt}"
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
            except Exception:
                pass
    res = clean_generated_post("".join(out))
    if not res:
        raise RuntimeError("Duck.ai 空レスポンス")
    return res


def _call_deepai_http(api_key: str, custom_url: str, sys_prompt: str, user_prompt: str) -> str:
    endpoint = custom_url or "https://api.deepai.org/api/text-generator"
    headers = {"User-Agent": "XAutoPost-AI/1.0"}
    if api_key:
        headers["api-key"] = api_key
    boundary = f"----XBotForm{random.randint(100000, 999999)}"
    combined = f"{sys_prompt}\n\n{user_prompt}"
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
    """AIチャットUIの『応答を生成しています』等の生成中プレースホルダ文字列か判定する"""
    s = re.sub(r"\s+", " ", str(line or "").strip()).lower()
    if not s or len(s) > 60:
        return False
    return bool(
        re.fullmatch(
            r"(?:応答|回答|返信|メッセージ|テキスト|文章)?を?(?:生成|作成)(?:していま?す|中)[.。…]*",
            s,
        )
        or re.fullmatch(
            r"(?:考え|思考|推論|入力|処理|読み込み|ロード|準備|分析|検索)中[.。…]*",
            s,
        )
        or re.fullmatch(
            r"(?:thinking|reasoning|generating(?:\s+(?:a\s+)?(?:response|reply|answer|text|message))?|loading|typing|analyzing|searching|working(?:\s+on\s+it)?)[.。…]*",
            s,
        )
    )


def _is_ui_noise_line(line: str, extra_ui_set: set[str] | None = None) -> bool:
    s = str(line or "").strip()
    if not s:
        return True
    low = re.sub(r"\s+", " ", s).lower()
    if extra_ui_set and len(s) <= 50 and not any(ch in s for ch in "。！？!?") and low in extra_ui_set:
        return True
    if _is_hard_ui_footer_line(s) or _is_loading_status_line(s):
        return True
    noise_exact = {
        "copy", "copy code", "コピー", "コードをコピー",
        "regenerate", "再生成", "retry", "やり直す", "もう一度試す",
        "share", "共有", "feedback", "good response", "bad response",
        "良い回答", "悪い回答", "高く評価", "低く評価",
        "new chat", "新しいチャット", "clear", "クリア", "履歴を消去", "チャットを消去",
        "send", "送信", "stop", "停止", "生成を停止", "stop generating",
        "ask anything", "ask duck.ai", "何でも聞いてください", "メッセージを入力",
        "message duck.ai", "duck.ai", "draft", "下書き", "show draft",
        "投稿文はこちらです。", "投稿文はこちらです",
        "最新の回答へ移動", "下にスクロール", "scroll to bottom", "scroll down",
        "ツール", "tools", "速い", "fast", "思考", "thinking", "pro",
        "思考プロセス", "推論を表示", "show thinking",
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
    if re.fullmatch(r"\d+\s*/\s*\d+", low) or re.fullmatch(r"[・•.\-_=|/\\#*]+", low):
        return True
    return False


def _clean_extracted_web_noise(text: str, ui_tokens: list[str] | None = None) -> str:
    """AIチャットUIのボタン表記・発言者名・モデル名・下部ツールバー・免責フッター等を除去する"""
    extra_ui_set: set[str] = set()
    for tok in (ui_tokens or []):
        for part in str(tok or "").splitlines():
            p = re.sub(r"\s+", " ", part.strip()).lower()
            if p and len(p) <= 50 and not any(ch in p for ch in "。！？!?"):
                extra_ui_set.add(p)

    lines = [ln.rstrip() for ln in str(text or "").splitlines()]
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
      - 最新アシスタント回答テキスト（UIノイズ除去済み）
      - 生成中判定（祖先要素の非表示・opacity:0考慮、大文字小文字不問Stop/停止ボタン、SVG停止矩形、生成中テキスト）
      - 回答完了フッターボタン数（thumbs/good/bad/share/regenerate 等。※カード内コピーボタン除外）
    を同時取得する。
    """
    js = r"""
    ({ anchor, anchorShort, promptHead }) => {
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
                });
                const chromeEls = root.querySelectorAll('nav, footer, aside, header');
                chromeEls.forEach((el) => {
                    if (el.querySelector && el.querySelector('p, pre, code, article')) return;
                    const t = (el.innerText || '').trim();
                    if (t && t.length <= 50 && !/[。！？!?]/.test(t)) toks.push(t);
                });
            }
            return toks;
        };

        // 1) 生成中判定
        let generating = false;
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
                txt === '生成を停止' || txt === 'stop generating' || txt === 'stop' || txt === '停止' || txt === '中止'
            ) {
                generating = true;
                break;
            }
            // 入力フォーム内の停止ボタン（四角SVGのみ。空欄時の通常submit/ボイスボタンは停止扱いしない）を検知
            const formEl = b.closest ? b.closest('form') : null;
            if (formEl || (b.parentElement && b.parentElement.querySelector && b.parentElement.querySelector('textarea, [contenteditable="true"]'))) {
                const svg = b.querySelector('svg');
                if (svg) {
                    const rects = svg.querySelectorAll('rect');
                    const others = svg.querySelectorAll('path, circle, polygon, polyline, line');
                    if (
                        rects.length === 1 &&
                        others.length === 0 &&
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
        if (!generating && mainRoot && mainRoot.querySelector) {
            const busyEl = mainRoot.querySelector('[aria-busy="true"], [data-is-streaming="true"], [data-streaming="true"]');
            if (busyEl && isActuallyVisible(busyEl)) {
                generating = true;
            }
        }
        const mainText = (mainRoot && mainRoot.innerText) ? mainRoot.innerText : '';
        if (!generating && mainText) {
            const tail = mainText.slice(-1500);
            if (/(?:^|\n)\s*(?:応答を生成しています|回答を生成しています|返信を生成しています|生成中|考え中|Generating response|Thinking\.{0,3})[.。…]*\s*(?:$|\n)/i.test(tail)) {
                generating = true;
            }
        }

        // 2) 回答完了時の下部アクションボタン数（thumbs/good/bad/regenerate 等、ヘッダー共有やカード内コピー除外）
        let footerActionCount = 0;
        const actionBtns = mainRoot ? mainRoot.querySelectorAll('button, [role="button"]') : [];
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
                footerActionCount++;
            }
        }

        // 3) 回答本文候補を複数収集し、Python側でノイズ・挨拶行除去後に空でない最良候補を採用する
        const turnSelectors = [
            '[data-message-author-role="assistant"]',
            '[data-testid="assistant-message"]',
            '[data-role="assistant"]',
            'model-response',
            '.font-claude-response',
            '.message.bot',
            '[class*="bot-message"]',
            '[class*="ai-message"]',
            '[class*="assistant-message"]',
            '[data-testid="conversation-turn"]',
            '[data-testid="chat-message"]',
            'article',
            'main [class*="markdown"]',
            'main [class*="prose"]',
            '.prose',
            'main pre, main code',
        ];
        const bodyTxt = mainText || ((document.body && document.body.innerText) ? document.body.innerText : '');
        const compBody = compact(bodyTxt);
        const bodyTail = ((cAnchor && compBody.includes(cAnchor)) || (cAnchorShort && cAnchorShort.length >= 6 && compBody.includes(cAnchorShort)))
            ? sliceAfterAnchor(bodyTxt)
            : '';

        const candidates = [];
        const seenCand = new Set();
        for (const sel of turnSelectors) {
            const nodes = Array.from(document.querySelectorAll(sel));
            for (let i = nodes.length - 1; i >= 0; i--) {
                const node = nodes[i];
                if (node.querySelector && node.querySelector('textarea, [contenteditable="true"]')) {
                    continue;
                }
                let txt = (node.innerText || '').trim();
                if (!txt) continue;
                const compTxt = compact(txt);
                if ((cAnchor && compTxt.includes(cAnchor)) || (cAnchorShort && cAnchorShort.length >= 6 && compTxt.includes(cAnchorShort))) {
                    txt = sliceAfterAnchor(txt);
                } else if (promptHead && txt.startsWith(promptHead)) {
                    continue;
                }
                if (txt && txt.length >= 4 && txt.length <= 12000 && !seenCand.has(txt)) {
                    seenCand.add(txt);
                    candidates.push({
                        text: txt,
                        uiTokens: collectUiTokens(node),
                    });
                    if (candidates.length >= 8) break;
                }
            }
            if (candidates.length >= 8) break;
        }

        return JSON.stringify({
            candidates,
            bodyTail,
            body: bodyTxt,
            bodyUiTokens: collectUiTokens(mainRoot),
            generating,
            footerActionCount,
        });
    }
    """
    prompt_head = (sent_prompt or "")[:18].strip()
    anchor_short = (prompt_anchor or "")[-10:]
    try:
        raw_res = page.evaluate(js, {"anchor": prompt_anchor, "anchorShort": anchor_short, "promptHead": prompt_head})
        if not raw_res:
            return {"text": "", "generating": False, "footer_action_count": 0}
        obj = json.loads(raw_res)
        cands = obj.get("candidates") or []
        body_tail = obj.get("bodyTail", "")
        cur_body = obj.get("body", "")
        body_ui_tokens = obj.get("bodyUiTokens") or []
        generating = bool(obj.get("generating"))
        footer_cnt = int(obj.get("footerActionCount") or 0)

        tail_clean = _clean_extracted_web_noise(body_tail, ui_tokens=body_ui_tokens) if body_tail else ""
        tail_post = clean_generated_post(tail_clean) if tail_clean else ""

        best_extracted = ""
        best_post = ""
        for cand in cands:
            c_txt = cand.get("text", "")
            c_tokens = cand.get("uiTokens") or body_ui_tokens
            ext = _clean_extracted_web_noise(c_txt, ui_tokens=c_tokens)
            post_chk = clean_generated_post(ext)
            if post_chk and (not best_post or len(post_chk) > len(best_post)):
                best_extracted = ext
                best_post = post_chk

        if tail_post and (not best_post or (len(tail_post) > len(best_post) + 8 and best_post in tail_post)):
            best_extracted = tail_clean
            best_post = tail_post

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
                diff_clean = _clean_extracted_web_noise("\n".join(new_lines), ui_tokens=body_ui_tokens)
                diff_post = clean_generated_post(diff_clean)
                if diff_post:
                    best_extracted = diff_clean
                    best_post = diff_post

        return {
            "text": best_extracted,
            "generating": generating,
            "footer_action_count": footer_cnt,
        }
    except Exception:
        return {"text": "", "generating": False, "footer_action_count": 0}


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
    """Duck.ai / TalkAI / Venice 等で初回表示される同意・開始ボタンを自動クリック（高速JS事前判定付き）"""
    btn_texts = (
        "Get Started",
        "Agree and Continue",
        "Agree & Continue",
        "I Agree",
        "Accept",
        "Continue",
        "Start Chatting",
        "同意して続行",
        "同意する",
        "はじめる",
        "始める",
        "次へ",
        "閉じる",
    )
    try:
        has_candidate = page.evaluate(
            """(labels) => {
                const set = new Set(labels.map(x => x.toLowerCase()));
                const els = document.querySelectorAll('button, [role="button"]');
                for (const el of els) {
                    const r = el.getBoundingClientRect();
                    if (r.width <= 0 || r.height <= 0) continue;
                    const txt = (el.innerText || el.textContent || el.getAttribute('aria-label') || '').trim().toLowerCase();
                    if (set.has(txt)) return true;
                }
                return false;
            }""",
            list(btn_texts),
        )
        if not has_candidate:
            return
    except Exception:
        pass
    for label in btn_texts:
        try:
            btn = page.get_by_role("button", name=label).first
            if btn.count() > 0 and btn.is_visible(timeout=150):
                btn.click()
                time.sleep(0.2)
        except Exception:
            pass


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

    combined_prompt = f"{sys_prompt}\n\n{user_prompt}"
    prompt_anchor = _build_prompt_anchor(combined_prompt)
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
            page = None
            for pg in context.pages:
                try:
                    if host_kw and host_kw in (pg.url or "").lower():
                        page = pg
                        break
                except Exception:
                    pass
            if page is None:
                page = context.new_page()
            else:
                page.bring_to_front()
            page.goto(target_url, wait_until="domcontentloaded", timeout=35000)

            input_selectors = [
                'textarea[id="prompt-textarea"]',
                'div[id="prompt-textarea"][contenteditable="true"]',
                'textarea[name="searchbox_input"]',
                'textarea[placeholder]:not([disabled])',
                'div[contenteditable="true"][role="textbox"]',
                'rich-textarea div[contenteditable="true"]',
                'textarea:not([disabled])',
                'div[contenteditable="true"]',
                'form input[type="text"]:not([disabled])',
            ]

            def _find_visible_input():
                js_find = """(sels) => {
                    for (let i = 0; i < sels.length; i++) {
                        const els = document.querySelectorAll(sels[i]);
                        for (const el of els) {
                            const st = window.getComputedStyle(el);
                            if (!st || st.display === 'none' || st.visibility === 'hidden') continue;
                            const r = el.getBoundingClientRect();
                            if (r.width > 0 && r.height > 0) return i;
                        }
                    }
                    return -1;
                }"""
                for frame in [page.main_frame] + [fr for fr in page.frames if fr != page.main_frame]:
                    try:
                        matched_idx = frame.evaluate(js_find, input_selectors)
                        if matched_idx is not None and matched_idx >= 0:
                            loc = frame.locator(input_selectors[matched_idx]).first
                            if loc.count() > 0:
                                return loc
                    except Exception:
                        pass
                return None

            _dismiss_nologin_intro_dialogs(page)
            input_loc = None
            ready_deadline = time.time() + 8.0
            dismissed_retry = False
            while time.time() < ready_deadline:
                input_loc = _find_visible_input()
                if input_loc is not None:
                    break
                if not dismissed_retry and time.time() + 6.5 < ready_deadline:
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

            input_loc.click()
            time.sleep(0.08)
            try:
                input_loc.fill(combined_prompt)
            except Exception:
                page.keyboard.insert_text(combined_prompt)
            time.sleep(0.12)

            sent = False
            for send_sel in (
                'button[data-testid="send-button"]',
                'button[aria-label*="Send" i]',
                'button[aria-label*="送信"]',
                'button[type="submit"]',
                'button:has-text("送信")',
                'button:has-text("Send")',
            ):
                btn = page.locator(send_sel).first
                try:
                    if btn.count() > 0 and btn.is_visible(timeout=200) and btn.is_enabled():
                        btn.click()
                        sent = True
                        break
                except Exception:
                    pass
            if not sent:
                page.keyboard.press("Enter")

            stop_flag_path = os.path.join(app_dir or get_app_dir(), "stop_bot.flag")
            deadline = time.time() + 90
            stable_text = ""
            last_seen = ""
            last_change_ts = time.time()
            while time.time() < deadline:
                if os.path.exists(stop_flag_path):
                    raise RuntimeError("停止指示によりAI生成を中断しました。")
                time.sleep(0.25)
                probe = _probe_web_ai_state(
                    page,
                    before_body=before_body,
                    sent_prompt=combined_prompt,
                    prompt_anchor=prompt_anchor,
                )
                cur = probe.get("text", "")
                if cur and cur != before_text and not _is_loading_status_line(cur):
                    generating = bool(probe.get("generating"))
                    action_cnt = int(probe.get("footer_action_count") or 0)
                    if cur != last_seen:
                        last_seen = cur
                        last_change_ts = time.time()
                    elif generating:
                        last_change_ts = time.time()
                    else:
                        unchanged_sec = time.time() - last_change_ts
                        has_end_punct = cur[-1] in "。！？.!?\n」』）)"
                        looks_complete = (len(cur) >= 20) and has_end_punct
                        ready_candidate = False
                        # 完了ツールバー出現済みかつ明らかな途中切れでなければ0.45s安定で確認へ
                        if action_cnt > before_action_cnt and (len(cur) >= 16 or has_end_punct) and unchanged_sec >= 0.45:
                            ready_candidate = True
                        else:
                            # 長文・複数段落の合間のポーズで途中コピーしないよう十分待ってから確認する
                            min_wait = 2.5 if looks_complete else 5.0
                            if unchanged_sec >= min_wait:
                                ready_candidate = True

                        if ready_candidate:
                            time.sleep(0.25)
                            confirm = _probe_web_ai_state(
                                page,
                                before_body=before_body,
                                sent_prompt=combined_prompt,
                                prompt_anchor=prompt_anchor,
                            )
                            c_txt = confirm.get("text", "")
                            c_gen = bool(confirm.get("generating"))
                            if not c_gen and c_txt == cur:
                                stable_text = c_txt
                                break
                            if c_txt and c_txt != cur:
                                last_seen = c_txt
                            last_change_ts = time.time()
                else:
                    last_change_ts = time.time()
            if not stable_text and last_seen and last_seen != before_text:
                stable_text = last_seen

            cleaned = clean_generated_post(stable_text)
            if not cleaned:
                if logger:
                    logger.warning(f"⚠️ [AI窓抽出空] {engine}: stable={len(stable_text)}, last_seen={len(last_seen)}, before={len(before_text)}")
                raise RuntimeError(f"AI専用ウィンドウ ({engine}) から回答を取得できませんでした。")
            if logger:
                logger.info(f"📥 [AI窓抽出] {engine}: {len(cleaned)}文字 -> {cleaned[:60]}...")
            return cleaned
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
            return _call_gemini_api(api_key, custom_url, chosen_model, sys_prompt, user_prompt)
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
    if s.startswith("xai-"):
        return "grok"
    if s.startswith("pplx-"):
        return "perplexity"
    low = s.lower()
    if "11434" in low:
        return "ollama"
    if "1234" in low:
        return "lmstudio"
    return None


def _parse_named_or_positional(raw_val: str, keep_empty_positional: bool = False) -> tuple[dict[str, list[str]], list[str]]:
    """
    カンマ区切り入力を「エンジン名付き指定 (groq=... / groq:...)」と「順番指定リスト」に分離する。
    http:// や https:// などのURLや OpenRouterの :free スラッグを壊さないよう、
    接頭辞が SUPPORTED_AI_ENGINES に完全一致する場合のみエンジン名指定として扱う。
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
            if left.strip().lower() in SUPPORTED_AI_ENGINES:
                matched_eng = left.strip().lower()
                matched_val = right.strip()
        elif ":" in tok:
            left, right = tok.split(":", 1)
            if left.strip().lower() in SUPPORTED_AI_ENGINES:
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
        if eng in SUPPORTED_AI_ENGINES and eng not in out:
            out.append(eng)
    # エンジン空欄時はログイン不要サイトを優先順に設定
    return out or ["duckai", "talkai", "deepai", "venice"]


def parse_fallback_candidates(
    fallback_spec: str,
    primary_engine: str,
    api_key_or_url: str,
    use_ai_window: bool,
) -> list[tuple[str, str]]:
    """
    AIフォールバック候補文字列を [(engine, model_override), ...] に解決する。
      - off / none / なし / 0 / 無効 -> [] (切替なし)
      - 空欄 -> 自動切替候補リスト（APIキー設定済み -> ログイン不要サイト優先 -> ローカルLLM -> 要ログインWebサイト）
      - 'duckai, talkai, gemini' -> 指定順リスト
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
                if e_part in SUPPORTED_AI_ENGINES:
                    items.append((e_part, m_part.strip()))
                    continue
            if ":" in t:
                e_part, m_part = t.split(":", 1)
                e_part = e_part.strip().lower()
                if e_part in SUPPORTED_AI_ENGINES:
                    items.append((e_part, m_part.strip()))
                    continue
            e_part = t.lower()
            if e_part in SUPPORTED_AI_ENGINES:
                items.append((e_part, ""))
        return items

    # 空欄 = 自動切替（1. APIキー設定済み -> 2. ログイン不要サイト優先 -> 3. ローカルLLM -> 4. 要ログインサイト）
    candidates = []
    named_apis, pos_apis = _parse_named_or_positional(api_key_or_url)
    for eng in ["groq", "gemini", "openrouter", "chatgpt", "deepseek", "grok", "claude", "mistral", "qwen", "perplexity"]:
        if eng in primary_set:
            continue
        has_hint = any(_detect_engine_from_key_hint(k) == eng for k in pos_apis)
        if eng in named_apis or has_hint or _resolve_api_key(eng, ""):
            candidates.append((eng, ""))

    for no_login_eng in ("duckai", "talkai", "deepai", "venice"):
        if no_login_eng not in primary_set and (no_login_eng, "") not in candidates:
            if no_login_eng == "duckai" or use_ai_window:
                candidates.append((no_login_eng, ""))

    for local_eng in ("ollama", "lmstudio"):
        if local_eng not in primary_set:
            candidates.append((local_eng, ""))

    if use_ai_window:
        for web_eng in ("gemini", "chatgpt", "grok", "claude", "copilot", "perplexity"):
            if web_eng not in primary_set and (web_eng, "") not in candidates:
                candidates.append((web_eng, ""))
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
    [(engine, model, api_or_url), ...] の実行順序リストを返す。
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
        # 1) エンジン名付き指定 (例: gemini=AIza..., groq=gsk_...)
        if eng in named_apis and named_apis[eng]:
            return named_apis[eng]
        # 2) キーのプレフィックス/URLから明確に対象エンジンが一致するものを優先
        hint_matches = [k for k in pos_apis if k and _detect_engine_from_key_hint(k) == eng]
        if hint_matches:
            return hint_matches
        # 3) 位置合わせ (pos_apis[slot_idx]) — ただし別エンジン固有プレフィックスキーなら流用しない
        if slot_idx < len(pos_apis) and pos_apis[slot_idx]:
            cand_k = pos_apis[slot_idx]
            hint = _detect_engine_from_key_hint(cand_k)
            if hint is None or hint == eng:
                return [cand_k]
        # 4) 単一API入力時は先頭スロットのエンジンに渡す（他エンジン固有プレフィックスでない場合）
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

    # ケース1: メインエンジンが1つだけで、複数モデルまたは複数APIキーがカンマ指定されている場合（同一エンジン内リトライ）
    if len(primary_engines) == 1 and not explicit_fallbacks:
        eng0 = primary_engines[0]
        mdls = named_models.get(eng0) or [m for m in pos_models if m] or [""]
        apis = named_apis.get(eng0) or [k for k in pos_apis if k and (_detect_engine_from_key_hint(k) in (None, eng0))] or _pick_api_for_slot(eng0, 0)
        for m in mdls:
            for a in apis:
                _add_attempt(eng0, m, a)
    else:
        # ケース2: 複数エンジン指定 (groq, gemini, duckai 等) と各スロットのモデル/APIを順番に対応付け
        for idx, eng in enumerate(primary_engines):
            mdls = _pick_model_for_slot(eng, idx)
            apis = _pick_api_for_slot(eng, idx)
            for m in mdls:
                for a in apis:
                    _add_attempt(eng, m, a)

        # 明示的フォールバック候補の追加（未登録なら後続スロットのモデル/APIも参照）
        base_offset = len(primary_engines)
        for j, (fb_eng, fb_mdl) in enumerate(explicit_fallbacks):
            slot = base_offset + j
            apis = _pick_api_for_slot(fb_eng, slot)
            mdl_val = fb_mdl or (_pick_model_for_slot(fb_eng, slot)[0])
            for a in apis:
                _add_attempt(fb_eng, mdl_val, a)

    # 自動フォールバック追加（off でない限り、設定済み・自動利用可能な残りのAIエンジンを末尾に追加）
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
) -> tuple[str, str]:
    """
    設定されたAIエンジン（複数カンマ指定対応） + モデル + APIキー/URL + フォールバック候補を使って
    Xポストを1件生成する。先頭のAIが失敗した場合は自動で次のAIへ切り替える。
    戻り値: (generated_text, used_engine)
    """
    primary_engine_raw = str(ai_settings.get("ai_engine") or "duckai").strip()
    model_raw = str(ai_settings.get("ai_model") or "").strip()
    fallback_spec = str(ai_settings.get("ai_fallback") or "").strip()
    raw_win = str(ai_settings.get("ai_window_link") if ai_settings.get("ai_window_link") is not None else "1").strip().lower()
    use_ai_window = raw_win not in ("0", "off", "false", "無効", "no")
    api_key_or_url_raw = str(ai_settings.get("ai_api_or_url") or "").strip()
    memo = str(ai_settings.get("memo") or "").strip()

    sys_prompt, user_prompt = build_tweet_generation_prompts(
        prompt_instruction=prompt_instruction,
        ai_settings=ai_settings,
        memo=memo,
    )

    attempts = _build_attempt_plan(
        primary_engine_raw=primary_engine_raw,
        model_raw=model_raw,
        fallback_spec=fallback_spec,
        api_key_or_url_raw=api_key_or_url_raw,
        use_ai_window=use_ai_window,
    )

    stop_flag_path = os.path.join(app_dir or get_app_dir(), "stop_bot.flag")
    errors = []
    for idx, (eng, mdl, api_item) in enumerate(attempts):
        if os.path.exists(stop_flag_path):
            raise RuntimeError("停止指示によりAI生成を中断しました。")
        try:
            if logger:
                tag = "メイン" if idx == 0 else f"自動フォールバック#{idx}"
                logger.info(f"🤖 [AI生成/{tag}] エンジン={eng} / モデル={mdl or '既定自動'} / AI専用窓={'ON' if use_ai_window else 'OFF'}")
            txt = _call_single_engine(
                eng, mdl, api_item, use_ai_window, sys_prompt, user_prompt, app_dir=app_dir, logger=logger
            )
            if txt:
                if clean_id:
                    save_ai_history_entry(clean_id, txt, eng, app_dir=app_dir)
                return txt, eng
        except Exception as e:
            if os.path.exists(stop_flag_path):
                raise RuntimeError("停止指示によりAI生成を中断しました。") from e
            err_msg = f"{eng}: {e}"
            errors.append(err_msg)
            if logger:
                logger.warning(f"⚠️ AI生成失敗 ({err_msg}) -> 次のAI候補へ自動切替します")

    raise RuntimeError("すべてのAIエンジンで生成に失敗しました: " + " | ".join(errors[:5]))

