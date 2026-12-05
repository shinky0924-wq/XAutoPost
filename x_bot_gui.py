#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
X Auto Tweet Bot コントロールパネル (完全統合 GUI)
- 稼働状況ダッシュボード（アカウント×テーマ進捗・次回予定カウントダウン・1件テスト・時刻シミュレーション・休止/除外管理）
- テーマ・ポスト直編集（Excelを開かずにアカウント・テーマ別の設定変更 / ポスト編集 / 一括リセット / 新規作成）
- Chromeプロファイル管理（作成 / 一覧 / リネーム / 削除 / 手動Chrome完全分離起動 / ログイン状態一括チェック）
- アカウント情報.xlsx 管理
- 画像＆クールダウン管理（image_history.json 可視化・リセット）
- アカウント別ログ（log/<アカウント>.log）＆スクリーンショット（screenshots/<アカウント>/）ビューア
"""

import os
import re
import sys
import glob
import json
import time
import queue
import atexit
import shutil
import threading
import subprocess
import unicodedata
from datetime import datetime, time as dt_time
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, simpledialog, filedialog

try:
    import openpyxl
    HAS_OPENPYXL = True
except Exception:
    HAS_OPENPYXL = False

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except Exception:
    HAS_PIL = False

try:
    import update_themes_excel as theme_helper
    HAS_THEME_HELPER = True
except Exception:
    theme_helper = None
    HAS_THEME_HELPER = False

try:
    import account_portability
    HAS_PORTABILITY = True
except Exception:
    account_portability = None
    HAS_PORTABILITY = False

FALLBACK_AI_ENGINES = [
    "duckai", "gemini", "venice", "plai", "deepai", "copilot", "pollinations",
    "groq", "chatgpt", "grok", "claude", "perplexity",
    "deepseek", "qwen", "mistral", "openrouter",
    "ollama", "lmstudio", "chrome_builtin",
]

FALLBACK_AI_PROMPT_DEFS = [
    {
        "key": "ai_intro",
        "label": "導入文",
        "color": "F1F5F9",
        "default": "",
        "desc": "AIへ渡すプロンプトの先頭部分（導入文・固定プロンプト）を設定します（空欄の場合はAIへ送信されません）",
    },
    {
        "key": "ai_role",
        "label": "あなたの役割",
        "color": "EDE9FE",
        "default": "",
        "desc": "AIにどのような立場で投稿を作成させるかを設定します（空欄で省略可）",
    },
    {
        "key": "ai_persona",
        "label": "キャラ設定",
        "color": "E0E7FF",
        "default": "あなたはX(Twitter)で役立つ発信をする親しみやすく魅力的なユーザーです。",
        "desc": "アカウントの人物像・性格・立場を設定します（空欄で省略可）",
    },
    {
        "key": "ai_target_audience",
        "label": "ターゲット層",
        "color": "E0F2FE",
        "default": "日々の暮らしや仕事を少し良くしたいと思っている20〜40代のユーザー。小さな悩みや気づきに共感しやすい層。",
        "desc": "誰に向けて発信するのか（属性・悩み・読者心理など）を設定します（空欄で省略可）",
    },
    {
        "key": "ai_post_purpose",
        "label": "ポストの目的",
        "color": "ECFCCB",
        "default": "",
        "desc": "発信によって何を達成したいのか（認知・信頼・保存・共感など）を指定します（空欄で省略可）",
    },
    {
        "key": "ai_knowledge",
        "label": "アカウント知識DB",
        "color": "CCFBF1",
        "default": "",
        "desc": "投稿作成に使用する専門知識・店舗情報・自店の強み(USP)などを記述します（空欄で省略可）",
    },
    {
        "key": "ai_post_theme",
        "label": "投稿テーマ（切り口）",
        "color": "F0FDF4",
        "default": "",
        "desc": "どのような話題を、どんな視点で発信するか（A〜H一覧貼り付け時は「1クリック交互展開」元になり、実行時は順番に選ばれた1件のみ送信）",
    },
    {
        "key": "ai_post_goal",
        "label": "具体的なCTA（行動喚起）",
        "color": "FEF9C3",
        "default": "読者の共感や納得を引き出し、いいね・保存・プロフィール閲覧・固定ポストの確認やリプライなど次の行動へ自然につなげること。",
        "desc": "読者にどのような行動を促すか（いいね・保存・プロフ閲覧など）を指定します（空欄で省略可）",
    },
    {
        "key": "ai_tone_rules",
        "label": "口調・文体ルール",
        "color": "FEF3C7",
        "default": "一人称は使わず自然なです・ます調で、親しみやすく柔らかい文体にしてください。絵文字は文末に0〜1個まで、感嘆符（！）の連続は控えてください。",
        "desc": "言葉遣い・文章の長さ・絵文字など、文章のトーンと文体ルールを指定します（空欄で省略可）",
    },
    {
        "key": "ai_post_conditions",
        "label": "今回のポスト条件・依頼内容",
        "color": "F3E8FF",
        "default": "",
        "desc": "今回作成するポストのテーマや条件を記述します（下段の交互行から選ばれた切り口・トピックも自動でここに反映されます・空欄で省略可）",
    },
    {
        "key": "ai_main_prompt",
        "label": "ポスト作成指示",
        "color": "EFF6FF",
        "default": "ターゲット層の悩みや関心に寄り添った、思わず共感や保存をしたくなる自然な日本語のXポストを作成してください。ハッシュタグや絵文字の多用は控えてください。",
        "desc": "投稿文を作成する際の具体的な手順・構成を記述してください（改行を保持したままAIへ送信されます）",
    },
    {
        "key": "ai_creation_policy",
        "label": "作成方針（自動選定）",
        "color": "FCE7F3",
        "default": "",
        "desc": "テーマ・構成・切り口などの自動選択方針を記述します（空欄で省略可）",
    },
    {
        "key": "ai_ng_rules",
        "label": "NGルール",
        "color": "FEE2E2",
        "default": "・「素晴らしいですね！」「応援しています！」などの定型的なお世辞やAIっぽい表現は禁止\n・宣伝・営業・勧誘・誇張・虚偽情報・過度なハッシュタグ（#）は禁止",
        "desc": "禁止事項・誇張・虚偽情報・AIっぽい定型表現の禁止などを記述します（空欄で省略可）",
    },
    {
        "key": "ai_output_rules",
        "label": "出力ルール",
        "color": "ECFDF5",
        "default": "※出力は投稿するメッセージ本文のみ（140文字以内・URLや出典リンクは含めない）で返してください。挨拶や前置き（例：「了解しました」「投稿案:」）や引用符などの余計な注釈は一切含めないでください。",
        "desc": "文字数・投稿数・出力形式（URL禁止・本文のみ等）を指定します（空欄で省略可）",
    },
]

try:
    import ai_post_engine
    HAS_AI_ENGINE = True
except Exception:
    ai_post_engine = None
    HAS_AI_ENGINE = False


LEGACY_IGNORED_SHEETS = {"設定", "日常ツイート", "自動削除設定", "アカウント設定", "AI出力NG語句"}
IMAGE_COOLDOWN_SAME_DAYS = 30
IMAGE_COOLDOWN_CROSS_DAYS = 7


def get_app_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def normalize_text(val) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%H:%M")
    if isinstance(val, dt_time):
        return val.strftime("%H:%M")
    return unicodedata.normalize("NFKC", str(val)).strip()


def sanitize_profile_name(raw_name: str) -> str:
    cleaned = str(raw_name or "").strip().lstrip("@").strip()
    return re.sub(r'[<>:"/\\|?*]', "_", cleaned)


def parse_single_time_to_minutes(token: str) -> int | None:
    s = normalize_text(token)
    if not s:
        return None
    s = re.sub(r'\s+', '', s)
    is_pm = ("午後" in s or "pm" in s.lower())
    s_clean = re.sub(r'(翌|午前|午後|am|pm)', '', s, flags=re.IGNORECASE)
    m = re.match(r'^(\d{1,2})\s*(?::(\d{1,2})|時(?:(半)|(\d{1,2})分?)?)?$', s_clean)
    if not m:
        return None
    hour = int(m.group(1))
    if m.group(2) is not None:
        minute = int(m.group(2))
    elif m.group(3) == "半":
        minute = 30
    elif m.group(4) is not None:
        minute = int(m.group(4))
    else:
        minute = 0
    if is_pm and 1 <= hour <= 11:
        hour += 12
    if hour == 24 and minute == 0:
        return 24 * 60
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        return None
    return hour * 60 + minute


def is_time_in_ranges(time_spec, now_dt: datetime | None = None) -> bool:
    raw = normalize_text(time_spec)
    if not raw or raw.lower() in ("none", "nan", "終日", "24時間", "いつでも", "常時", "all"):
        return True
    if now_dt is None:
        now_dt = datetime.now()
    cur_min = now_dt.hour * 60 + now_dt.minute
    segments = [seg.strip() for seg in re.split(r'[,、;\n/]+', raw) if seg.strip()]
    if not segments:
        return True
    valid_range_found = False
    for seg in segments:
        unified = re.sub(r'(?:から|〜|～|~|−|–|—|ー|-|\bto\b)', '~', seg, flags=re.IGNORECASE)
        parts = [p.strip() for p in unified.split('~') if p.strip()]
        if len(parts) < 2:
            single_m = parse_single_time_to_minutes(parts[0]) if parts else None
            if single_m is not None:
                valid_range_found = True
                if cur_min == single_m:
                    return True
            continue
        s_min = parse_single_time_to_minutes(parts[0])
        e_min = parse_single_time_to_minutes(parts[1])
        if s_min is None or e_min is None:
            continue
        valid_range_found = True
        if s_min == 0 and e_min == 0:
            return True
        if s_min <= e_min:
            if s_min <= cur_min <= e_min:
                return True
        else:
            if cur_min >= s_min or cur_min <= e_min:
                return True
    return False if valid_range_found else True


def is_today_allowed(weekday_spec, now_dt: datetime | None = None) -> bool:
    raw = normalize_text(weekday_spec)
    if not raw or raw.lower() in ("毎日", "全日", "すべて", "all", "*", "none", "nan"):
        return True
    if now_dt is None:
        now_dt = datetime.now()
    wd = now_dt.weekday()
    if "平日" in raw or "月~金" in raw or "月-金" in raw or "月〜金" in raw:
        return wd < 5
    if "土日" in raw or "週末" in raw:
        return wd >= 5
    jp_days = ["月", "火", "水", "木", "金", "土", "日"]
    en_days = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"]
    low = raw.lower()
    matched = any(ch in raw for ch in jp_days) or any(ed in low for ed in en_days)
    if not matched:
        return True
    return (jp_days[wd] in raw) or (en_days[wd] in low)


def find_chrome_executable() -> str | None:
    candidates = []
    if sys.platform == "win32":
        for env_key in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_key)
            if base:
                candidates.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))
        try:
            import winreg
            for root, subkey in (
                (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"),
                (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"),
            ):
                try:
                    with winreg.OpenKey(root, subkey) as key:
                        val, _ = winreg.QueryValueEx(key, "")
                        if val:
                            candidates.append(val)
                except OSError:
                    pass
        except ImportError:
            pass
        for cmd_name in ("chrome.exe", "chrome"):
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


def find_python_cli() -> str:
    exe = sys.executable
    if exe and os.path.basename(exe).lower() == "pythonw.exe":
        py_cli = os.path.join(os.path.dirname(exe), "python.exe")
        if os.path.isfile(py_cli):
            return py_cli
    return exe or "python"


def _kill_pid_tree(pid: int) -> None:
    if not pid or pid <= 0:
        return
    if sys.platform == "win32":
        try:
            subprocess.run(
                ["taskkill", "/PID", str(int(pid)), "/T", "/F"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=5,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except Exception:
            pass
    else:
        try:
            import signal
            os.kill(int(pid), signal.SIGTERM)
        except Exception:
            pass


def kill_external_bots_on_windows() -> int:
    if sys.platform != "win32":
        return 0
    ps_script = (
        "$cnt = 0; "
        "$procs = Get-CimInstance Win32_Process | Where-Object { "
        "  $_.Name -eq 'X_AutoTweetBot.exe' -or "
        "  (($_.Name -eq 'python.exe' -or $_.Name -eq 'pythonw.exe') -and $_.CommandLine -like '*auto_tweet_playwright.py*') "
        "}; "
        "foreach ($p in $procs) { "
        "  try { "
        "    & taskkill /PID $p.ProcessId /T /F 2>$null | Out-Null; "
        "    Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue; "
        "    $cnt++ "
        "  } catch {} "
        "}; "
        "Write-Output $cnt"
    )
    try:
        res = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=10,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        out = (res.stdout or "").strip().splitlines()
        return int(out[-1]) if out and out[-1].isdigit() else 0
    except Exception:
        return 0


def close_all_session_browsers(app_dir: str, sessions_root: str, spawned_procs: list | None = None) -> None:
    """
    アプリ終了時に AI専用固定ウィンドウ (_AI_DEDICATED_WINDOW) と
    すべてのアカウント用ウィンドウ (browser_sessions/*) をプロセスツリーごと閉じて終了する。
    （※ ユーザー個人の通常Chromeプロファイルには触れない）
    """
    ai_port = getattr(ai_post_engine, "AI_WINDOW_CDP_PORT", 9333) if HAS_AI_ENGINE else 9333
    ai_prof = getattr(ai_post_engine, "AI_WINDOW_PROFILE_NAME", "_AI_DEDICATED_WINDOW") if HAS_AI_ENGINE else "_AI_DEDICATED_WINDOW"

    if HAS_AI_ENGINE and hasattr(ai_post_engine, "close_fixed_ai_chrome_window"):
        try:
            ai_post_engine.close_fixed_ai_chrome_window(app_dir=app_dir, port=ai_port, kill_by_ps=False)
        except Exception:
            pass

    for proc in list(spawned_procs or []):
        try:
            if proc is not None and proc.poll() is None:
                _kill_pid_tree(proc.pid)
                if proc.poll() is None:
                    proc.terminate()
        except Exception:
            pass

    if sessions_root and os.path.isdir(sessions_root):
        norm_root = os.path.abspath(sessions_root)
        if sys.platform == "win32":
            patterns = [norm_root, ai_prof, f"--remote-debugging-port={int(ai_port)}"]
            try:
                import ctypes
                buf = ctypes.create_unicode_buffer(1024)
                if ctypes.windll.kernel32.GetShortPathNameW(norm_root, buf, 1024) and buf.value:
                    if buf.value not in patterns:
                        patterns.append(buf.value)
            except Exception:
                pass
            parent_and_dir = os.path.join(os.path.basename(os.path.dirname(norm_root)), os.path.basename(norm_root))
            if parent_and_dir and parent_and_dir not in patterns:
                patterns.append(parent_and_dir)

            cond_parts = [f"$_.CommandLine -like '*{pat.replace(chr(39), chr(39) * 2)}*'" for pat in patterns if pat]
            cond_expr = " -or ".join(cond_parts)
            ps_script = (
                "$procs = Get-CimInstance Win32_Process | Where-Object { "
                "  ($_.Name -eq 'chrome.exe' -or $_.Name -eq 'msedge.exe' -or $_.Name -eq 'chromium.exe' -or $_.Name -eq 'chrome_launcher.exe' -or $_.Name -eq 'chrome-headless-shell.exe') -and "
                f"  ({cond_expr}) "
                "}; "
                "foreach ($p in $procs) { "
                "  try { "
                "    & taskkill /PID $p.ProcessId /T /F 2>$null | Out-Null; "
                "    Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue "
                "  } catch {} "
                "}"
            )
            try:
                subprocess.run(
                    ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=10,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
            except Exception:
                pass

        for entry in os.listdir(norm_root):
            pdir = os.path.join(norm_root, entry)
            if not os.path.isdir(pdir):
                continue
            for lock_name in ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"):
                lp = os.path.join(pdir, lock_name)
                if os.path.exists(lp) or os.path.islink(lp):
                    try:
                        os.remove(lp)
                    except Exception:
                        pass


def is_pid_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    if sys.platform == "win32":
        try:
            import ctypes
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            STILL_ACTIVE = 259
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
            if not handle:
                return False
            try:
                exit_code = ctypes.c_ulong()
                if kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                    return exit_code.value == STILL_ACTIVE
                return True
            finally:
                kernel32.CloseHandle(handle)
        except Exception:
            return False
    try:
        os.kill(pid, 0)
        return True
    except Exception:
        return False


def check_any_bot_running_fast(app_dir: str) -> bool:
    pid_file = os.path.join(app_dir, "bot_running.pid")
    if not os.path.exists(pid_file):
        return False
    try:
        with open(pid_file, "r", encoding="utf-8") as f:
            pid = int(f.read().strip())
        if is_pid_alive(pid):
            return True
    except Exception:
        pass
    try:
        os.remove(pid_file)
    except Exception:
        pass
    return False


def request_graceful_stop(app_dir: str) -> None:
    flag_path = os.path.join(app_dir, "stop_bot.flag")
    try:
        with open(flag_path, "w", encoding="utf-8") as f:
            f.write("stop")
    except Exception:
        pass


def get_active_bot_profile(app_dir: str) -> str:
    p = os.path.join(app_dir, "bot_active_profile.txt")
    if not os.path.exists(p):
        return ""
    try:
        with open(p, "r", encoding="utf-8") as f:
            return f.read().strip()
    except Exception:
        return ""


def load_paused_set(app_dir: str) -> set[str]:
    p = os.path.join(app_dir, "paused_accounts.json")
    if not os.path.exists(p):
        return set()
    try:
        with open(p, "r", encoding="utf-8") as f:
            arr = json.load(f)
        if isinstance(arr, list):
            return {sanitize_profile_name(x).lower() for x in arr if str(x).strip()}
    except Exception:
        pass
    return set()


def save_paused_set(app_dir: str, paused: set[str]) -> None:
    p = os.path.join(app_dir, "paused_accounts.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump(sorted(paused), f, ensure_ascii=False, indent=2)


def load_suspended_entries(app_dir: str) -> list[dict]:
    p = os.path.join(app_dir, "suspended_accounts.txt")
    entries = []
    if not os.path.exists(p):
        return entries
    try:
        with open(p, "r", encoding="utf-8") as f:
            for idx, line in enumerate(f):
                raw = line.strip()
                if not raw:
                    continue
                parts = raw.split(",", 2)
                handle = parts[0].strip()
                ts = parts[1].strip() if len(parts) > 1 else ""
                reason = parts[2].strip() if len(parts) > 2 else ""
                entries.append({
                    "index": idx,
                    "handle": handle,
                    "clean_id": handle.replace("@", "").strip().lower(),
                    "timestamp": ts,
                    "reason": reason,
                    "raw": raw,
                })
    except Exception:
        pass
    return entries


def read_json_safe(path: str, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


class XBotControlPanel:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.app_dir = get_app_dir()
        os.chdir(self.app_dir)
        self.sessions_root = os.path.join(self.app_dir, "browser_sessions")
        self.log_root = os.path.join(self.app_dir, "log")
        self.ss_root = os.path.join(self.app_dir, "screenshots")
        self.images_root = os.path.join(self.app_dir, "images")
        for d in (self.sessions_root, self.log_root, self.ss_root, self.images_root):
            os.makedirs(d, exist_ok=True)

        self.bot_proc: subprocess.Popen | None = None
        self._spawned_chrome_procs: list[subprocess.Popen] = []
        self.log_queue: queue.Queue[str] = queue.Queue()
        self.external_running = False
        self._preview_photo_ref = None
        self._img_preview_ref = None
        self._theme_tweets_cache: list[dict] = []
        self._selected_post_index: int | None = None
        self._is_current_ai_sheet: bool = False
        self._custom_profile_rows_cache: list[dict] | None = None

        self._closing = threading.Event()
        self._exit_cleaned = False
        self._dash_req_id = 0
        self._dash_lock = threading.Lock()
        self._status_snapshot_lock = threading.Lock()
        self._latest_status_snapshot: dict | None = None
        self._last_badge_state: tuple | None = None
        self._last_ai_badge_state: bool | None = None
        self._last_active_task_txt: str = ""
        self._last_ai_alive: bool = False
        self._bot_status_mtime: float = -1.0
        self._bot_status_cache: dict = {}
        self._dirty_tabs: set[str] = {"themes", "profiles", "accounts", "images", "logs"}

        self.root.title("X Auto Tweet Bot コントロールパネル (統合GUI)")
        self.root.geometry("1160x780")
        self.root.minsize(920, 620)
        self.root.configure(bg="#0f172a")

        self._setup_styles()
        self._build_ui()

        self.notebook.bind("<<NotebookTabChanged>>", self._on_notebook_tab_changed)
        threading.Thread(target=self._status_poll_worker, daemon=True).start()

        self.root.after(20, self._initial_async_load)
        self.root.after(150, self._poll_log_queue)
        self.root.after(350, self._poll_bot_status)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        atexit.register(self._atexit_cleanup)

    def _setup_styles(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        default_font = ("Yu Gothic UI", 9)
        style.configure(".", font=default_font)
        style.configure("TNotebook", background="#0f172a", borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            background="#1e293b",
            foreground="#cbd5e1",
            padding=[12, 7],
            font=("Yu Gothic UI", 9, "bold"),
        )
        style.map("TNotebook.Tab", background=[("selected", "#1e3a8a")], foreground=[("selected", "#ffffff")])
        style.configure("Dark.TFrame", background="#0f172a")
        style.configure(
            "Treeview",
            background="#0b1220",
            foreground="#e2e8f0",
            fieldbackground="#0b1220",
            rowheight=25,
            font=("Yu Gothic UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            background="#1e3a8a",
            foreground="#ffffff",
            font=("Yu Gothic UI", 9, "bold"),
        )
        style.map("Treeview", background=[("selected", "#2563eb")])

    def _build_ui(self):
        # ===== Top Control Bar =====
        header = tk.Frame(self.root, bg="#111827", pady=10, padx=14, highlightthickness=1, highlightbackground="#1f2937")
        header.pack(fill=tk.X)

        left_hdr = tk.Frame(header, bg="#111827")
        left_hdr.pack(side=tk.LEFT, fill=tk.X, expand=True)

        tk.Label(
            left_hdr,
            text="X Auto Tweet Bot コントロールパネル",
            font=("Yu Gothic UI", 13, "bold"),
            fg="#ffffff",
            bg="#111827",
        ).pack(anchor="w")

        info_row = tk.Frame(left_hdr, bg="#111827")
        info_row.pack(anchor="w", pady=(3, 0))

        self.status_badge = tk.Label(
            info_row,
            text="● 停止中",
            font=("Yu Gothic UI", 9, "bold"),
            fg="#cbd5e1",
            bg="#334155",
            padx=10,
            pady=2,
        )
        self.status_badge.pack(side=tk.LEFT)

        self.ai_win_badge = tk.Label(
            info_row,
            text="🤖 AI窓: 待機中",
            font=("Yu Gothic UI", 8, "bold"),
            fg="#ddd6fe",
            bg="#312e81",
            padx=8,
            pady=2,
        )
        self.ai_win_badge.pack(side=tk.LEFT, padx=(6, 0))

        self.active_task_lbl = tk.Label(
            info_row,
            text="",
            font=("Yu Gothic UI", 9, "bold"),
            fg="#38bdf8",
            bg="#111827",
            padx=8,
        )
        self.active_task_lbl.pack(side=tk.LEFT)

        tk.Label(
            info_row,
            text=f"フォルダ: {self.app_dir}",
            font=("Yu Gothic UI", 8),
            fg="#94a3b8",
            bg="#111827",
        ).pack(side=tk.LEFT)

        btn_bar = tk.Frame(header, bg="#111827")
        btn_bar.pack(side=tk.RIGHT)

        btn_row1 = tk.Frame(btn_bar, bg="#111827")
        btn_row1.pack(anchor="e", pady=(0, 5))

        self.btn_start = tk.Button(
            btn_row1,
            text="▶ ボット開始",
            command=self.start_bot,
            font=("Yu Gothic UI", 10, "bold"),
            bg="#10b981",
            fg="#052e16",
            activebackground="#34d399",
            relief=tk.FLAT,
            padx=14,
            pady=5,
            cursor="hand2",
        )
        self.btn_start.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_stop = tk.Button(
            btn_row1,
            text="■ ボット停止",
            command=self.stop_bot,
            font=("Yu Gothic UI", 10, "bold"),
            bg="#ef4444",
            fg="#ffffff",
            activebackground="#f87171",
            relief=tk.FLAT,
            padx=14,
            pady=5,
            cursor="hand2",
        )
        self.btn_stop.pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            btn_row1,
            text="🤖 AI専用固定窓",
            command=self.launch_ai_fixed_window,
            font=("Yu Gothic UI", 9, "bold"),
            bg="#6d28d9",
            fg="#f5f3ff",
            activebackground="#7c3aed",
            relief=tk.FLAT,
            padx=10,
            pady=5,
            cursor="hand2",
        ).pack(side=tk.LEFT)

        btn_row2 = tk.Frame(btn_bar, bg="#111827")
        btn_row2.pack(anchor="e")

        self.btn_export_zip = tk.Button(
            btn_row2,
            text="📤 アカウント書き出し (.zip)",
            command=self.export_account_zip_ui,
            font=("Yu Gothic UI", 9, "bold"),
            bg="#0284c7",
            fg="#ffffff",
            activebackground="#0ea5e9",
            relief=tk.FLAT,
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_export_zip.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_import_zip = tk.Button(
            btn_row2,
            text="📥 アカウント取り込み (.zip)",
            command=self.import_account_zip_ui,
            font=("Yu Gothic UI", 9, "bold"),
            bg="#0d9488",
            fg="#ffffff",
            activebackground="#14b8a6",
            relief=tk.FLAT,
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_import_zip.pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            btn_row2,
            text="📁 フォルダ",
            command=lambda: self.open_path(self.app_dir),
            font=("Yu Gothic UI", 9, "bold"),
            bg="#334155",
            fg="#e2e8f0",
            relief=tk.FLAT,
            padx=10,
            pady=4,
            cursor="hand2",
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            btn_row2,
            text="🗕 最小化",
            command=self.root.iconify,
            font=("Yu Gothic UI", 9),
            bg="#1e293b",
            fg="#cbd5e1",
            relief=tk.FLAT,
            padx=8,
            pady=4,
            cursor="hand2",
        ).pack(side=tk.LEFT)

        # ===== Main Tabs =====
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.tab_dashboard = ttk.Frame(self.notebook, style="Dark.TFrame")
        self.tab_themes = ttk.Frame(self.notebook, style="Dark.TFrame")
        self.tab_profiles = ttk.Frame(self.notebook, style="Dark.TFrame")
        self.tab_accounts = ttk.Frame(self.notebook, style="Dark.TFrame")
        self.tab_images = ttk.Frame(self.notebook, style="Dark.TFrame")
        self.tab_logs = ttk.Frame(self.notebook, style="Dark.TFrame")

        self.notebook.add(self.tab_dashboard, text=" 📊 稼働状況・テスト ")
        self.notebook.add(self.tab_themes, text=" 📝 テーマ・ポスト編集 ")
        self.notebook.add(self.tab_profiles, text=" 👤 Chromeプロファイル ")
        self.notebook.add(self.tab_accounts, text=" 🔑 アカウント情報 ")
        self.notebook.add(self.tab_images, text=" 🖼️ 画像＆クールダウン ")
        self.notebook.add(self.tab_logs, text=" 🖥️ ログ＆📸スクショ ")

        self._build_dashboard_tab()
        self._build_themes_tab()
        self._build_profiles_tab()
        self._build_accounts_tab()
        self._build_images_tab()
        self._build_logs_tab()

    def _initial_async_load(self):
        self.refresh_dashboard()

    def _get_tab_key(self, tab_widget) -> str:
        mapping = {
            str(self.tab_dashboard): "dashboard",
            str(self.tab_themes): "themes",
            str(self.tab_profiles): "profiles",
            str(self.tab_accounts): "accounts",
            str(self.tab_images): "images",
            str(self.tab_logs): "logs",
        }
        return mapping.get(str(tab_widget), "")

    def _refresh_tab_by_key(self, key: str):
        self._dirty_tabs.discard(key)
        if key == "dashboard":
            self.refresh_dashboard()
        elif key == "themes":
            self.refresh_theme_account_list()
        elif key == "profiles":
            self.refresh_profiles()
        elif key == "accounts":
            self.refresh_accounts()
            self.refresh_excel_files()
        elif key == "images":
            self.refresh_image_folders()
        elif key == "logs":
            self.refresh_log_file_list()
            self.refresh_screenshot_accounts()

    def _on_notebook_tab_changed(self, _event=None):
        try:
            cur = self.notebook.select()
        except Exception:
            return
        key = self._get_tab_key(cur)
        if key and key in self._dirty_tabs:
            self._refresh_tab_by_key(key)

    def refresh_all_views(self):
        self._dirty_tabs.update({"dashboard", "themes", "profiles", "accounts", "images", "logs"})
        try:
            cur_key = self._get_tab_key(self.notebook.select())
        except Exception:
            cur_key = "dashboard"
        if cur_key:
            self._refresh_tab_by_key(cur_key)
        if cur_key != "dashboard":
            self._dirty_tabs.discard("dashboard")
            self.refresh_dashboard()

    # --------------------------------------------------
    # Tab 1: 稼働状況・テスト (Dashboard)
    # --------------------------------------------------
    def _build_dashboard_tab(self):
        container = tk.Frame(self.tab_dashboard, bg="#0f172a", padx=8, pady=8)
        container.pack(fill=tk.BOTH, expand=True)

        top_bar = tk.Frame(container, bg="#1e293b", padx=10, pady=8, highlightthickness=1, highlightbackground="#334155")
        top_bar.pack(fill=tk.X, pady=(0, 8))

        tk.Button(
            top_bar, text="↻ 状況更新", command=self.refresh_dashboard,
            font=("Yu Gothic UI", 9, "bold"), bg="#334155", fg="#f8fafc", relief=tk.FLAT, padx=10, pady=5, cursor="hand2"
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            top_bar, text="⏸ 一時停止 / 再開 切替", command=self.toggle_pause_selected_dashboard,
            font=("Yu Gothic UI", 9, "bold"), bg="#d97706", fg="#ffffff", relief=tk.FLAT, padx=10, pady=5, cursor="hand2"
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            top_bar, text="⚡ 選択を1件テスト投稿", command=self.test_post_selected_dashboard,
            font=("Yu Gothic UI", 9, "bold"), bg="#0284c7", fg="#ffffff", relief=tk.FLAT, padx=10, pady=5, cursor="hand2"
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            top_bar, text="🔍 ログイン状態一括確認", command=self.run_session_check_ui,
            font=("Yu Gothic UI", 9, "bold"), bg="#7c3aed", fg="#ffffff", relief=tk.FLAT, padx=10, pady=5, cursor="hand2"
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            top_bar, text="🚫 除外リスト管理", command=self.open_blacklist_modal,
            font=("Yu Gothic UI", 9, "bold"), bg="#7f1d1d", fg="#fecaca", relief=tk.FLAT, padx=10, pady=5, cursor="hand2"
        ).pack(side=tk.RIGHT)

        # Simulator sub-bar
        sim_bar = tk.Frame(container, bg="#1e293b", padx=10, pady=6, highlightthickness=1, highlightbackground="#334155")
        sim_bar.pack(fill=tk.X, pady=(0, 8))

        tk.Label(sim_bar, text="🧪 時刻シミュレーション (HH:MM 例 20:30):", fg="#cbd5e1", bg="#1e293b", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT)
        self.sim_time_var = tk.StringVar(value=datetime.now().strftime("%H:%M"))
        tk.Entry(
            sim_bar, textvariable=self.sim_time_var, width=8, font=("Consolas", 10),
            bg="#0b1220", fg="#ffffff", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#475569"
        ).pack(side=tk.LEFT, padx=(6, 6), ipady=2)
        tk.Button(
            sim_bar, text="この時刻で投稿対象を判定", command=self.simulate_time_schedule,
            font=("Yu Gothic UI", 9, "bold"), bg="#0f766e", fg="#ffffff", relief=tk.FLAT, padx=10, pady=3, cursor="hand2"
        ).pack(side=tk.LEFT, padx=(0, 12))

        self.dash_summary_lbl = tk.Label(sim_bar, text="", fg="#94a3b8", bg="#1e293b", font=("Yu Gothic UI", 9))
        self.dash_summary_lbl.pack(side=tk.RIGHT)

        # Main Dashboard Treeview
        table_card = tk.Frame(container, bg="#1e293b", padx=8, pady=8, highlightthickness=1, highlightbackground="#334155")
        table_card.pack(fill=tk.BOTH, expand=True)

        cols = ("acc", "acc_state", "theme", "rule", "remain", "out_time", "now_judge", "last_post", "next_eta")
        self.dash_tree = ttk.Treeview(table_card, columns=cols, show="headings")
        headers = [
            ("acc", "アカウント", 120),
            ("acc_state", "状態", 90),
            ("theme", "テーマ(シート)", 130),
            ("rule", "時間 / 曜日 / 間隔", 210),
            ("remain", "未投稿 / 全件", 95),
            ("out_time", "時間外", 65),
            ("now_judge", "現在判定", 130),
            ("last_post", "最終投稿", 135),
            ("next_eta", "次回予定(残り)", 125),
        ]
        for cid, txt, w in headers:
            self.dash_tree.heading(cid, text=txt)
            self.dash_tree.column(cid, width=w, anchor=tk.CENTER if cid not in ("acc", "theme", "rule") else tk.W)

        yscroll = ttk.Scrollbar(table_card, orient=tk.VERTICAL, command=self.dash_tree.yview)
        self.dash_tree.configure(yscrollcommand=yscroll.set)
        self.dash_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        yscroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.dash_tree.bind("<Double-Button-1>", lambda _e: self._jump_from_dashboard_to_theme())

    def _find_account_excel_path(self, clean_id: str) -> str | None:
        for cand in (f"{clean_id}.xlsx", f"@{clean_id}.xlsx", f"tweets_{clean_id}.xlsx"):
            p = os.path.join(self.app_dir, cand)
            if os.path.exists(p):
                return p
        return None

    @staticmethod
    def _row_cell(rows: list[tuple], r1: int, c1: int):
        if r1 <= 0 or c1 <= 0 or r1 > len(rows):
            return None
        row = rows[r1 - 1]
        if c1 > len(row):
            return None
        return row[c1 - 1]

    def _read_excel_sheets_fast(self, excel_path: str, target_sheet: str | None = None, max_rows: int = 5000) -> dict[str, list[tuple]]:
        result: dict[str, list[tuple]] = {}
        if not HAS_OPENPYXL or not excel_path or not os.path.exists(excel_path):
            return result
        wb = None
        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
            names = [target_sheet] if (target_sheet and target_sheet in wb.sheetnames) else [
                s for s in wb.sheetnames if s not in LEGACY_IGNORED_SHEETS
            ]
            for sname in names:
                ws = wb[sname]
                rows = list(ws.iter_rows(max_row=max_rows, values_only=True))
                while rows and not any(v is not None and str(v).strip() != "" for v in rows[-1]):
                    rows.pop()
                result[sname] = rows
        except Exception:
            pass
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass
        return result

    @staticmethod
    def _parse_active_str_keep(raw_val, default: str = "有効") -> str:
        s = normalize_text(raw_val)
        if not s:
            return default
        low = s.lower()
        if low in ("無効", "停止", "off", "false", "0", "disable", "disabled", "no", "×", "✕"):
            return "無効"
        if low in ("有効", "on", "true", "1", "enable", "enabled", "yes", "○", "◯"):
            return "有効"
        return default

    def _parse_banner_fast(self, rows: list[tuple], settings: dict) -> bool:
        a1 = normalize_text(self._row_cell(rows, 1, 1))
        b1 = normalize_text(self._row_cell(rows, 1, 2))
        c1 = normalize_text(self._row_cell(rows, 1, 3))
        if not ("実行時間" in a1 and ("曜日" in b1 or "間隔" in c1)):
            return False

        row1 = rows[0] if rows else ()
        max_c = min(max(len(row1), 6), 12)
        col_map: dict[str, int] = {}
        for c in range(1, max_c + 1):
            h = normalize_text(self._row_cell(rows, 1, c)).lower()
            if not h:
                continue
            if "実行時間" in h and "time_range" not in col_map:
                col_map["time_range"] = c
            elif "曜日" in h and "weekdays" not in col_map:
                col_map["weekdays"] = c
            elif "間隔" in h and "interval" not in col_map:
                col_map["interval"] = c
            elif "モード" in h and "mode" not in col_map:
                col_map["mode"] = c
            elif ("有効" in h or "状態" in h or h == "status") and "active" not in col_map:
                col_map["active"] = c
            elif "メモ" in h and "memo" not in col_map:
                col_map["memo"] = c

        t_range = normalize_text(self._row_cell(rows, 2, col_map.get("time_range", 1)))
        wk = normalize_text(self._row_cell(rows, 2, col_map.get("weekdays", 2)))
        iv = normalize_text(self._row_cell(rows, 2, col_map.get("interval", 3)))
        if t_range:
            settings["time_range"] = t_range
        if wk:
            settings["weekdays"] = wk
        if iv:
            settings["interval"] = iv

        act_col = col_map.get("active")
        mode_col = col_map.get("mode")
        memo_col = col_map.get("memo")
        if act_col is None:
            d2_low = normalize_text(self._row_cell(rows, 2, 4)).lower()
            if d2_low in ("有効", "無効", "停止", "on", "off", "1", "0", "true", "false"):
                act_col = 4
                if memo_col is None:
                    memo_col = 5
            else:
                act_col = 5
                if mode_col is None:
                    mode_col = 4
                if memo_col is None:
                    memo_col = 6

        if mode_col is not None:
            md = normalize_text(self._row_cell(rows, 2, mode_col))
            if md:
                if md.startswith("0") or ("上" in md and "ランダム" not in md):
                    settings["mode"] = "0: 上から順"
                elif md.startswith("1") or "ランダム" in md:
                    settings["mode"] = "1: ランダム"
                else:
                    settings["mode"] = md

        raw_act = self._row_cell(rows, 2, act_col)
        if normalize_text(raw_act):
            settings["active"] = self._parse_active_str_keep(raw_act, settings.get("active", "有効"))

        if memo_col is not None:
            memo_v = str(self._row_cell(rows, 2, memo_col) or "").strip()
            if memo_v:
                settings["memo"] = memo_v
        return True

    def _parse_ai_rows_fast(self, rows: list[tuple], fallback_settings: dict | None = None) -> tuple[dict, list[dict]]:
        fb = fallback_settings or {}
        defs = theme_helper.AI_PROMPT_PROFILE_DEFS if HAS_THEME_HELPER else FALLBACK_AI_PROMPT_DEFS
        settings = {
            "time_range": fb.get("time_range", "0:00-0:00"),
            "weekdays": fb.get("weekdays", "毎日"),
            "interval": fb.get("interval", "120~360分"),
            "mode": fb.get("mode", "1: ランダム"),
            "active": fb.get("active", "有効"),
            "memo": fb.get("memo", theme_helper.DEFAULT_AI_MEMO if HAS_THEME_HELPER else ""),
            "ai_engine": "duckai",
            "ai_model": "",
            "ai_fallback": "",
            "ai_window_link": "1",
            "ai_api_or_url": "",
            "ai_hashtags": "",
            "ai_same_retry_enabled": "1",
            "ai_ng_words": "",
            "ai_same_retry_count": "3",
            "ai_skip_wait_range": "10~30分",
            "ai_skip_db_enabled": "1",
        }

        self._parse_banner_fast(rows, settings)

        # AIエンジン行を動的検出（Rows 1..12）
        for r in range(1, min(len(rows), 12) + 1):
            if "AIエンジン" in normalize_text(self._row_cell(rows, r, 1)):
                val_r = r + 1
                if val_r <= len(rows):
                    eng = normalize_text(self._row_cell(rows, val_r, 1)).lower()
                    if eng:
                        settings["ai_engine"] = eng
                    settings["ai_model"] = str(self._row_cell(rows, val_r, 2) or "").strip()
                    settings["ai_fallback"] = str(self._row_cell(rows, val_r, 3) or "").strip()
                    raw_win = normalize_text(self._row_cell(rows, val_r, 4)).lower()
                    if raw_win in ("0", "off", "false", "無効", "no"):
                        settings["ai_window_link"] = "0"
                    elif raw_win:
                        settings["ai_window_link"] = "1"
                    settings["ai_api_or_url"] = str(self._row_cell(rows, val_r, 5) or "").strip()
                    settings["ai_hashtags"] = str(self._row_cell(rows, val_r, 6) or "").strip()
                break

        # NG語句・同一AIリトライ・スキップ待機時間・スキップDB登録行（Rows 3..9）
        for ctrl_r in range(3, min(len(rows), 9) + 1):
            row_hdrs = [normalize_text(self._row_cell(rows, ctrl_r, c)) for c in range(1, 7)]
            joined = " ".join(row_hdrs)
            if ("NG語句" in joined) or ("同一AIリトライ" in joined) or ("スキップ時待機時間" in joined) or ("スキップ時DB" in joined):
                val_r = ctrl_r + 1
                if val_r <= len(rows):
                    raw_re = normalize_text(self._row_cell(rows, val_r, 1)).lower()
                    if raw_re in ("0", "off", "false", "無効", "no"):
                        settings["ai_same_retry_enabled"] = "0"
                    elif raw_re:
                        settings["ai_same_retry_enabled"] = "1"
                    settings["ai_ng_words"] = str(self._row_cell(rows, val_r, 2) or "").strip()
                    raw_cnt = normalize_text(self._row_cell(rows, val_r, 3))
                    if raw_cnt:
                        try:
                            settings["ai_same_retry_count"] = str(max(1, min(10, int(float(raw_cnt)))))
                        except Exception:
                            settings["ai_same_retry_count"] = "3"
                    raw_wait = str(self._row_cell(rows, val_r, 4) or "").strip()
                    if raw_wait:
                        settings["ai_skip_wait_range"] = raw_wait
                    raw_db = normalize_text(self._row_cell(rows, val_r, 5)).lower()
                    if raw_db in ("0", "off", "false", "無効", "no"):
                        settings["ai_skip_db_enabled"] = "0"
                    elif raw_db:
                        settings["ai_skip_db_enabled"] = "1"
                break

        header_row = 9 + len(defs) + 1
        header_names = (
            "ツイート文章", "ポスト文章", "ツイート本文", "本文", "text",
            "aiプロンプト", "プロンプト",
        )
        for r in range(1, min(len(rows), 45) + 1):
            row = rows[r - 1]
            for c_val in row[1:12]:
                nv = normalize_text(c_val).lower()
                if nv in header_names or nv.startswith("aiプロンプト"):
                    header_row = r
                    break
            else:
                continue
            break

        label_to_key: dict[str, str] = {}
        for num_idx, d in enumerate(defs):
            norm_lbl = normalize_text(d["label"])
            clean_lbl = re.sub(r"^\d+[\.．\s]*", "", norm_lbl).strip()
            num_s = f"{num_idx:02d}"
            label_to_key[norm_lbl] = d["key"]
            label_to_key[f"# {norm_lbl}"] = d["key"]
            label_to_key[f"{num_s}. {clean_lbl}"] = d["key"]
            label_to_key[f"{num_s} {clean_lbl}"] = d["key"]
            label_to_key[clean_lbl] = d["key"]

        label_to_key.update({
            "00. 導入文": "ai_intro",
            "00 導入文": "ai_intro",
            "導入文": "ai_intro",
            "固定プロンプト": "ai_intro",
            "あなたの役割": "ai_role",
            "キャラ設定": "ai_persona",
            "ターゲット層": "ai_target_audience",
            "ポストの目的": "ai_post_purpose",
            "アカウント知識DB": "ai_knowledge",
            "投稿テーマ(切り口)": "ai_post_theme",
            "具体的なCTA(行動喚起)": "ai_post_goal",
            "具体的なCTA": "ai_post_goal",
            "口調・文体ルール": "ai_tone_rules",
            "今回のポスト条件・依頼内容": "ai_post_conditions",
            "ポスト作成指示": "ai_main_prompt",
            "作成方針(自動選定)": "ai_creation_policy",
            "NGルール": "ai_ng_rules",
            "13. 出力ルール": "ai_output_rules",
            "13 出力ルール": "ai_output_rules",
            "出力ルール": "ai_output_rules",
            # 旧15項目・初期シート互換
            "01. アカウントの役割・発信目的": "ai_role",
            "アカウントの役割・発信目的": "ai_role",
            "02. キャラクター設定": "ai_persona",
            "キャラクター設定": "ai_persona",
            "03. 強み・アピールポイント(USP)": "_legacy_ai_usp",
            "強み・アピールポイント(USP)": "_legacy_ai_usp",
            "自店の強み・アピールポイント(USP)": "_legacy_ai_usp",
            "自店の強み・アピールポイント": "_legacy_ai_usp",
            "04. ターゲット層・読者心理": "ai_target_audience",
            "ターゲット層・読者心理": "ai_target_audience",
            "05. 発信する専門知識・前提情報": "ai_knowledge",
            "発信する専門知識・前提情報": "ai_knowledge",
            "06. 投稿の目的・役割": "ai_post_purpose",
            "投稿の目的・役割": "ai_post_purpose",
            "投稿の目的": "ai_post_purpose",
            "07. 投稿テーマ・カテゴリー": "ai_post_theme",
            "投稿テーマ・カテゴリー": "ai_post_theme",
            "投稿テーマ": "ai_post_theme",
            "08. 投稿の切り口・視点": "_legacy_ai_post_angle",
            "投稿の切り口・視点": "_legacy_ai_post_angle",
            "09. 投稿作成ルール・構成": "ai_main_prompt",
            "投稿作成ルール・構成": "ai_main_prompt",
            "プロンプト": "ai_main_prompt",
            "10. 口調・文体ルール": "ai_tone_rules",
            "11. 情報の正確性・信頼性": "_legacy_ai_accuracy",
            "情報の正確性・信頼性": "_legacy_ai_accuracy",
            "12. CTA・読者への行動設計": "ai_post_goal",
            "CTA・読者への行動設計": "ai_post_goal",
            "13. お手本サンプル": "_legacy_ai_examples",
            "お手本サンプル": "_legacy_ai_examples",
            "14. NGルール": "ai_ng_rules",
            "15. 出力ルール": "ai_output_rules",
            "ハッシュタグ": "ai_hashtags",
            "固定ハッシュタグ": "ai_hashtags",
            "NG語句": "ai_ng_words",
            "ng語句": "ai_ng_words",
        })

        profile_scan_start = 6
        for pr_hdr in range(4, min(header_row, 15)):
            if "プロンプト項目" in normalize_text(self._row_cell(rows, pr_hdr, 1)):
                profile_scan_start = pr_hdr + 1
                break
        profile_scan_end = min(len(rows), max(header_row - 1, profile_scan_start), 45)

        captured_rows: list[dict] = []
        seen_profile_labels = False
        for r in range(profile_scan_start, profile_scan_end + 1):
            raw_col_a = str(self._row_cell(rows, r, 1) or "").strip()
            raw_lbl = normalize_text(raw_col_a).lstrip("#").strip()
            if not raw_lbl:
                continue
            if ("プロンプト項目" in raw_lbl) or ("同一AIリトライ" in raw_lbl) or ("利用可能" in raw_lbl) or raw_lbl.startswith("【①") or raw_lbl.startswith("【ログイン"):
                continue
            lbl_sp = re.sub(r"\s+", " ", raw_lbl)
            target_key = label_to_key.get(raw_lbl) or label_to_key.get(lbl_sp)
            if not target_key:
                stripped = re.sub(r"^\d+[\.．\s]*", "", lbl_sp).strip()
                target_key = label_to_key.get(stripped)
            val = self._row_cell(rows, r, 2)
            val_s = "" if val is None else str(val)
            desc_s = str(self._row_cell(rows, r, 4) or "").strip()
            if target_key or (val_s and not raw_lbl.startswith("※")):
                seen_profile_labels = True
                captured_rows.append({"label": raw_col_a, "value": val_s, "desc": desc_s})
            if target_key and not target_key.startswith("_legacy_"):
                settings[target_key] = val_s

        std_labels = {normalize_text(d["label"]) for d in defs}
        captured_norm = [normalize_text(it["label"]).lstrip("#").strip() for it in captured_rows]
        if not seen_profile_labels:
            for d in defs:
                settings.setdefault(d["key"], d["default"])
        else:
            for d in defs:
                settings.setdefault(d["key"], "")
            if captured_norm and (len(captured_rows) != len(defs) or any(lbl not in std_labels for lbl in captured_norm)):
                settings["_custom_profile_rows"] = captured_rows

        prompts: list[dict] = []
        for r in range(header_row + 1, len(rows) + 1):
            txt = str(self._row_cell(rows, r, 2) or "").strip()
            pt = str(self._row_cell(rows, r, 3) or "").strip()
            img = str(self._row_cell(rows, r, 4) or "").strip()
            st = normalize_text(self._row_cell(rows, r, 5))
            dt = str(self._row_cell(rows, r, 6) or "").strip()
            if not txt and not img and not pt:
                continue
            prompts.append({
                "no": self._row_cell(rows, r, 1),
                "text": txt,
                "post_time": pt,
                "image": img,
                "status": "無効" if st in ("無効", "停止", "OFF", "off", "0", "false") else "有効",
                "posted_at": dt,
            })
        return settings, prompts

    def _parse_theme_rows_fast(self, rows: list[tuple], fallback_settings: dict) -> tuple[dict, list[dict]]:
        settings = dict(fallback_settings)
        has_banner = self._parse_banner_fast(rows, settings)

        hdr_row = 4 if has_banner else 1
        for r in range(3 if has_banner else 1, min(15, len(rows)) + 1):
            row = rows[r - 1]
            if any(normalize_text(v).lower() in ("ツイート文章", "ポスト文章", "ツイート本文", "本文", "text") for v in row[:12]):
                hdr_row = r
                break

        text_col, pt_col, img_col, st_col, dt_col, del_col = (
            2,
            (3 if has_banner else None),
            (4 if has_banner else 3),
            (5 if has_banner else 4),
            (6 if has_banner else 5),
            None,
        )
        if 1 <= hdr_row <= len(rows):
            for c_idx, val in enumerate(rows[hdr_row - 1], start=1):
                h = normalize_text(val).lower()
                if h in ("ツイート文章", "ポスト文章", "ツイート本文", "本文", "text"):
                    text_col = c_idx
                elif h in ("投稿時間", "投稿時間帯", "時間指定", "post_time", "time"):
                    pt_col = c_idx
                elif h in ("画像パス", "画像", "image"):
                    img_col = c_idx
                elif h in ("ステータス", "status"):
                    st_col = c_idx
                elif h in ("投稿日時", "posted_at"):
                    dt_col = c_idx
                elif "削除時間" in h or h in ("delete_time", "auto_delete"):
                    del_col = c_idx

        tweets: list[dict] = []
        for r in range(hdr_row + 1, len(rows) + 1):
            txt = str(self._row_cell(rows, r, text_col) or "").strip()
            if not txt:
                continue
            st_raw = normalize_text(self._row_cell(rows, r, st_col)).lower()
            if st_raw in ("posted", "投稿済み", "投稿済", "完了"):
                st = "posted"
            elif st_raw in ("skipped", "スキップ"):
                st = "skipped"
            else:
                st = "pending"
            tweets.append({
                "no": self._row_cell(rows, r, 1) if text_col != 1 else (len(tweets) + 1),
                "text": txt,
                "post_time": str(self._row_cell(rows, r, pt_col) or "").strip() if pt_col else "",
                "image": str(self._row_cell(rows, r, img_col) or "").strip() if img_col else "",
                "status": st,
                "posted_at": str(self._row_cell(rows, r, dt_col) or "").strip() if dt_col else "",
                "delete_time": str(self._row_cell(rows, r, del_col) or "").strip() if del_col else "",
            })
        return settings, tweets

    @staticmethod
    def _is_ai_rows_fast(rows: list[tuple], sname: str) -> bool:
        sname_low = sname.lower()
        if sname in LEGACY_IGNORED_SHEETS:
            return False
        for r in range(1, min(len(rows), 12) + 1):
            a_val = normalize_text(XBotControlPanel._row_cell(rows, r, 1))
            if "AIエンジン" in a_val or "プロンプト項目" in a_val:
                return True
        return sname_low.startswith("aiポスト") or sname_low == "ai"

    def _read_excel_theme_summary(self, excel_path: str, now_dt: datetime) -> list[dict]:
        summaries = []
        sheets_map = self._read_excel_sheets_fast(excel_path)
        for sname, rows in sheets_map.items():
            is_ai = self._is_ai_rows_fast(rows, sname)
            if is_ai:
                ai_st, prompts = self._parse_ai_rows_fast(rows)
                total = len(prompts)
                enabled_cnt, eligible, skipped_time = 0, 0, 0
                last_post = ""
                for pr in prompts:
                    dt_val = str(pr.get("posted_at") or "").strip()
                    if dt_val and dt_val > last_post:
                        last_post = dt_val
                    if str(pr.get("status") or "") == "無効":
                        continue
                    enabled_cnt += 1
                    pt_val = normalize_text(pr.get("post_time"))
                    if pt_val and not is_time_in_ranges(pt_val, now_dt=now_dt):
                        skipped_time += 1
                    else:
                        eligible += 1
                enabled = str(ai_st.get("active", "有効")) not in ("無効", "停止", "off", "false", "0")
                summaries.append({
                    "sheet_name": sname,
                    "is_ai": True,
                    "ai_engine": ai_st.get("ai_engine", "duckai"),
                    "time_range": ai_st.get("time_range", "0:00-0:00"),
                    "weekdays": ai_st.get("weekdays", "毎日"),
                    "interval": ai_st.get("interval", "120~360分"),
                    "enabled": enabled,
                    "total": total,
                    "unposted": enabled_cnt,
                    "eligible": eligible if total > 0 else 1,
                    "skipped_time": skipped_time,
                    "last_post": last_post,
                })
                continue

            st, tws = self._parse_theme_rows_fast(rows, {
                "time_range": "0:00-0:00",
                "weekdays": "毎日",
                "interval": "120~360分",
                "mode": "1: ランダム",
                "active": "有効",
            })
            enabled = str(st.get("active", "有効")) not in ("無効", "停止", "off", "false", "0")
            total = len(tws)
            unposted, eligible, skipped_time = 0, 0, 0
            last_post = ""
            for item in tws:
                dt_val = str(item.get("posted_at") or "").strip()
                if dt_val and dt_val > last_post:
                    last_post = dt_val
                if item.get("status") in ("posted", "skipped"):
                    continue
                unposted += 1
                pt_val = normalize_text(item.get("post_time"))
                if pt_val and not is_time_in_ranges(pt_val, now_dt=now_dt):
                    skipped_time += 1
                else:
                    eligible += 1
            summaries.append({
                "sheet_name": sname,
                "is_ai": False,
                "time_range": st.get("time_range", "0:00-0:00"),
                "weekdays": st.get("weekdays", "毎日"),
                "interval": st.get("interval", "120~360分"),
                "enabled": enabled,
                "total": total,
                "unposted": unposted,
                "eligible": eligible,
                "skipped_time": skipped_time,
                "last_post": last_post,
            })
        return summaries

    def refresh_dashboard(self, sim_dt: datetime | None = None, on_complete=None):
        if not hasattr(self, "dash_tree") or not HAS_OPENPYXL:
            return
        with self._dash_lock:
            self._dash_req_id += 1
            req_id = self._dash_req_id
        now_dt = sim_dt or datetime.now()

        def _worker():
            paused = load_paused_set(self.app_dir)
            suspended_map = {e["clean_id"]: e for e in load_suspended_entries(self.app_dir)}
            status_json = read_json_safe(os.path.join(self.app_dir, "bot_status.json"), {})
            next_map = status_json.get("next_post_times", {}) if isinstance(status_json, dict) else {}

            acc_path = os.path.join(self.app_dir, "アカウント情報.xlsx")
            insert_rows: list[tuple] = []
            active_cnt, paused_cnt = 0, 0
            if os.path.exists(acc_path):
                wb = None
                try:
                    wb = openpyxl.load_workbook(acc_path, data_only=True, read_only=True)
                    ws = wb["アカウント情報"] if "アカウント情報" in wb.sheetnames else wb.active
                    acc_uids = []
                    for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
                        uid = str(row[0] or "").strip() if row else ""
                        if uid:
                            acc_uids.append(uid)
                except Exception:
                    acc_uids = []
                finally:
                    if wb is not None:
                        try:
                            wb.close()
                        except Exception:
                            pass

                for uid in acc_uids:
                    if req_id != self._dash_req_id or self._closing.is_set():
                        return
                    clean_id = sanitize_profile_name(uid).lower()
                    if clean_id in suspended_map:
                        acc_state = "🚫 凍結除外"
                    elif clean_id in paused:
                        acc_state = "⏸ 一時休止"
                        paused_cnt += 1
                    else:
                        acc_state = "🟢 稼働対象"
                        active_cnt += 1

                    ex_path = self._find_account_excel_path(uid.replace("@", "").strip())
                    if not ex_path:
                        insert_rows.append((clean_id, acc_state, "(Excelなし)", "-", "-", "-", "⚠️ ファイルなし", "-", "-"))
                        continue

                    themes = self._read_excel_theme_summary(ex_path, now_dt)
                    if not themes:
                        insert_rows.append((clean_id, acc_state, "(シートなし)", "-", "-", "-", "⚠️ 空", "-", "-"))
                        continue

                    for t in themes:
                        sname = t["sheet_name"]
                        is_ai = bool(t.get("is_ai"))
                        if clean_id in suspended_map:
                            judge = "🚫 除外"
                        elif clean_id in paused:
                            judge = "⏸ 休止中"
                        elif not t["enabled"]:
                            judge = "⛔ テーマ無効"
                        elif not is_today_allowed(t["weekdays"], now_dt=now_dt):
                            judge = "📅 曜日外"
                        elif not is_time_in_ranges(t["time_range"], now_dt=now_dt):
                            judge = "⏳ 時間外"
                        elif is_ai and t["total"] == 0:
                            judge = "🟢 可 (AIメモ生成)"
                        elif t["total"] == 0:
                            judge = "📝 ポスト空"
                        elif t["eligible"] == 0 and t["skipped_time"] > 0:
                            judge = "⏳ 全件時間外"
                        elif is_ai:
                            judge = f"🟢 可 (AI {t['eligible']}枠)"
                        else:
                            judge = f"🟢 可 ({t['eligible']}件)"

                        eta_str = "-"
                        key = f"{clean_id}|{sname}"
                        if key in next_map:
                            try:
                                target_dt = datetime.strptime(next_map[key], "%Y-%m-%d %H:%M:%S")
                                diff = int((target_dt - datetime.now()).total_seconds())
                                if diff > 0:
                                    eta_str = f"{target_dt.strftime('%H:%M')} (あと{diff//60}分)"
                                else:
                                    eta_str = "順番待ち"
                            except Exception:
                                eta_str = next_map[key]

                        rule_str = f"{t['time_range']} / {t['weekdays']} / {t['interval']}"
                        if is_ai:
                            theme_disp = f"🤖 {sname} [{t.get('ai_engine', 'duckai')}]"
                            remain_str = f"AI有効 {t['unposted']}件" if t["total"] > 0 else "AIメモ自動"
                        else:
                            theme_disp = sname
                            remain_str = f"{t['unposted']} / {t['total']}"
                        insert_rows.append(
                            (clean_id, acc_state, theme_disp, rule_str, remain_str, str(t["skipped_time"]), judge, t["last_post"] or "-", eta_str)
                        )

            if not self._closing.is_set():
                self.root.after(0, lambda: self._apply_dashboard_rows(req_id, insert_rows, active_cnt, paused_cnt, now_dt, on_complete))

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_dashboard_rows(self, req_id: int, insert_rows: list[tuple], active_cnt: int, paused_cnt: int, now_dt: datetime, on_complete=None):
        if req_id != self._dash_req_id or not hasattr(self, "dash_tree"):
            return
        children = self.dash_tree.get_children()
        if children:
            self.dash_tree.delete(*children)
        for vals in insert_rows:
            self.dash_tree.insert("", tk.END, values=vals)
        self.dash_summary_lbl.config(
            text=f"稼働対象: {active_cnt}件 / 休止中: {paused_cnt}件 / 表示行数: {len(insert_rows)}行 ({now_dt.strftime('%H:%M')}基準)"
        )
        if on_complete:
            on_complete()

    def _extract_raw_theme_name(self, theme_disp: str) -> str:
        s = str(theme_disp or "").strip()
        if s.startswith("🤖 "):
            s = s[2:].strip()
            s = re.sub(r'\s*\[[^\]]+\]$', '', s).strip()
        return s

    def _refresh_dashboard_countdowns_only(self, status_json: dict | None = None):
        if not isinstance(status_json, dict):
            return
        cur_acc = status_json.get("current_account", "")
        cur_thm = status_json.get("current_theme", "")
        task_txt = f"▶ 処理中: @{cur_acc} ({cur_thm})" if cur_acc else ""
        if task_txt != self._last_active_task_txt:
            self._last_active_task_txt = task_txt
            self.active_task_lbl.config(text=task_txt)

        next_map = status_json.get("next_post_times", {})
        if not next_map or not hasattr(self, "dash_tree"):
            return
        now = datetime.now()
        for iid in self.dash_tree.get_children():
            vals = list(self.dash_tree.item(iid, "values"))
            if len(vals) >= 9:
                raw_thm = self._extract_raw_theme_name(vals[2])
                key = f"{vals[0]}|{raw_thm}"
                if key in next_map:
                    try:
                        target_dt = datetime.strptime(next_map[key], "%Y-%m-%d %H:%M:%S")
                        diff = int((target_dt - now).total_seconds())
                        new_eta = f"{target_dt.strftime('%H:%M')} (あと{diff//60}分{diff%60:02d}秒)" if diff > 0 else "順番待ち"
                        if vals[8] != new_eta:
                            vals[8] = new_eta
                            self.dash_tree.item(iid, values=vals)
                    except Exception:
                        pass

    def toggle_pause_selected_dashboard(self):
        sel = self.dash_tree.selection()
        if not sel:
            messagebox.showinfo("選択確認", "一時停止 / 再開を切り替えるアカウントの行を選択してください。")
            return
        vals = self.dash_tree.item(sel[0], "values")
        clean_id = str(vals[0]).lower()
        paused = load_paused_set(self.app_dir)
        if clean_id in paused:
            paused.remove(clean_id)
            state_msg = "稼働対象（再開）"
        else:
            paused.add(clean_id)
            state_msg = "一時休止"
        save_paused_set(self.app_dir, paused)
        self.refresh_dashboard()
        self.refresh_accounts()
        self.append_log(f"⏸ アカウント [@{clean_id}] を「{state_msg}」に変更しました。\n")

    def test_post_selected_dashboard(self):
        sel = self.dash_tree.selection()
        if not sel:
            messagebox.showinfo("選択確認", "テスト投稿したいアカウントの行を選択してください。")
            return
        vals = self.dash_tree.item(sel[0], "values")
        clean_id = str(vals[0]).strip()
        theme_name = self._extract_raw_theme_name(vals[2])
        if theme_name.startswith("("):
            theme_name = ""

        if (self.bot_proc is not None and self.bot_proc.poll() is None) or check_any_bot_running_fast(self.app_dir):
            messagebox.showwarning("稼働中", "通常ボットが稼働中のため、停止してから1件テスト投稿を実行してください。")
            return

        if not messagebox.askyesno(
            "1件テスト投稿の確認",
            f"アカウント「@{clean_id}」" + (f"（テーマ: {theme_name}）" if theme_name else "") + " の未投稿ツイートを1件だけテスト投稿しますか？",
        ):
            return

        py_script = os.path.join(self.app_dir, "auto_tweet_playwright.py")
        exe_path = os.path.join(self.app_dir, "X_AutoTweetBot.exe")
        if os.path.isfile(py_script):
            cmd = [find_python_cli(), "-u", py_script, "--test-account", clean_id]
        elif os.path.isfile(exe_path):
            cmd = [exe_path, "--test-account", clean_id]
        else:
            messagebox.showerror("エラー", "auto_tweet_playwright.py が見つかりません。")
            return
        if theme_name:
            cmd.extend(["--test-theme", theme_name])

        self._launch_bot_subprocess(cmd, f"\n=== ⚡ 1件テスト投稿開始 (@{clean_id}) ===\n")

    def run_session_check_ui(self):
        if (self.bot_proc is not None and self.bot_proc.poll() is None) or check_any_bot_running_fast(self.app_dir):
            messagebox.showwarning("稼働中", "ボット稼働中はプロファイルが競合するため、停止してからチェックを実行してください。")
            return
        py_script = os.path.join(self.app_dir, "auto_tweet_playwright.py")
        exe_path = os.path.join(self.app_dir, "X_AutoTweetBot.exe")
        if os.path.isfile(py_script):
            cmd = [find_python_cli(), "-u", py_script, "--check-sessions"]
        elif os.path.isfile(exe_path):
            cmd = [exe_path, "--check-sessions"]
        else:
            messagebox.showerror("エラー", "auto_tweet_playwright.py が見つかりません。")
            return
        self._launch_bot_subprocess(cmd, "\n=== 🔍 全プロファイル ログイン状態チェック開始 ===\n", on_done=self.refresh_profiles)

    def simulate_time_schedule(self):
        raw = self.sim_time_var.get().strip()
        m = parse_single_time_to_minutes(raw)
        if m is None or m >= 24 * 60:
            messagebox.showwarning("時刻入力エラー", "時刻は 20:30 や 7:00 の形式で入力してください。")
            return
        now = datetime.now()
        sim_dt = now.replace(hour=m // 60, minute=m % 60, second=0, microsecond=0)
        self.refresh_dashboard(
            sim_dt=sim_dt,
            on_complete=lambda: messagebox.showinfo("シミュレーション反映", f"{sim_dt.strftime('%H:%M')} 時点での各テーマ・ポスト判定を一覧に反映しました。"),
        )

    def _jump_from_dashboard_to_theme(self):
        sel = self.dash_tree.selection()
        if not sel:
            return
        vals = self.dash_tree.item(sel[0], "values")
        clean_id = str(vals[0]).strip()
        theme_name = self._extract_raw_theme_name(vals[2])
        ex_path = self._find_account_excel_path(clean_id)
        if not ex_path:
            return
        fname = os.path.basename(ex_path)
        self.refresh_theme_account_list()
        if fname in self.theme_acc_combo["values"]:
            self.theme_acc_var.set(fname)
            self.on_theme_account_changed()
            if theme_name in self.theme_sheet_combo["values"]:
                self.theme_sheet_var.set(theme_name)
                self.on_theme_sheet_changed()
            self.notebook.select(self.tab_themes)

    def open_blacklist_modal(self):
        win = tk.Toplevel(self.root)
        win.title("凍結・除外アカウント管理 (suspended_accounts.txt)")
        win.geometry("680x400")
        win.configure(bg="#0f172a")
        win.transient(self.root)

        tk.Label(
            win, text="現在自動除外されているアカウント一覧（誤検知だった場合は「除外解除」できます）",
            fg="#e2e8f0", bg="#0f172a", font=("Yu Gothic UI", 9, "bold"), padx=12, pady=8
        ).pack(anchor="w")

        tree = ttk.Treeview(win, columns=("handle", "ts", "reason"), show="headings", height=10)
        tree.heading("handle", text="アカウント")
        tree.heading("ts", text="検知日時")
        tree.heading("reason", text="理由")
        tree.column("handle", width=150)
        tree.column("ts", width=160)
        tree.column("reason", width=320)
        tree.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 10))

        def _reload():
            for iid in tree.get_children():
                tree.delete(iid)
            for e in load_suspended_entries(self.app_dir):
                tree.insert("", tk.END, values=(e["handle"], e["timestamp"], e["reason"]))

        def _unblock():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("選択", "解除するアカウントを選択してください。", parent=win)
                return
            target_handle = str(tree.item(sel[0], "values")[0]).strip()
            target_clean = target_handle.replace("@", "").lower()
            p = os.path.join(self.app_dir, "suspended_accounts.txt")
            if os.path.exists(p):
                with open(p, "r", encoding="utf-8") as f:
                    lines = [ln for ln in f if ln.strip() and ln.split(",")[0].strip().replace("@", "").lower() != target_clean]
                with open(p, "w", encoding="utf-8") as f:
                    f.writelines(lines)
            _reload()
            self.refresh_dashboard()
            self.append_log(f"🔓 [{target_handle}] を除外リストから解除しました。（アカウント情報.xlsx に未登録の場合は再追加してください）\n")

        _reload()
        btn_f = tk.Frame(win, bg="#0f172a", pady=8, padx=12)
        btn_f.pack(fill=tk.X)
        tk.Button(btn_f, text="🔓 選択アカウントを除外解除", command=_unblock, bg="#059669", fg="#ffffff", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=5, cursor="hand2").pack(side=tk.LEFT)
        tk.Button(btn_f, text="閉じる", command=win.destroy, bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=5, cursor="hand2").pack(side=tk.RIGHT)

    # --------------------------------------------------
    # Tab 2: テーマ・ポスト編集 (アカウント×テーマ別直編集)
    # --------------------------------------------------
    def _build_themes_tab(self):
        container = tk.Frame(self.tab_themes, bg="#0f172a", padx=8, pady=8)
        container.pack(fill=tk.BOTH, expand=True)

        # Row 0: Account & Theme Sheet selector
        sel_bar = tk.Frame(container, bg="#1e293b", padx=10, pady=8, highlightthickness=1, highlightbackground="#334155")
        sel_bar.pack(fill=tk.X, pady=(0, 8))

        tk.Label(sel_bar, text="対象アカウントExcel:", fg="#f8fafc", bg="#1e293b", font=("Yu Gothic UI", 9, "bold")).pack(side=tk.LEFT)
        self.theme_acc_var = tk.StringVar()
        self.theme_acc_combo = ttk.Combobox(sel_bar, textvariable=self.theme_acc_var, state="readonly", width=22)
        self.theme_acc_combo.pack(side=tk.LEFT, padx=(6, 6))
        self.theme_acc_combo.bind("<<ComboboxSelected>>", lambda _e: self.on_theme_account_changed())

        tk.Button(
            sel_bar, text="＋ 新規アカウントExcel作成", command=self.create_new_account_excel,
            font=("Yu Gothic UI", 8, "bold"), bg="#0284c7", fg="#ffffff", relief=tk.FLAT, padx=8, pady=4, cursor="hand2"
        ).pack(side=tk.LEFT, padx=(0, 14))

        tk.Label(sel_bar, text="テーマ(シート):", fg="#f8fafc", bg="#1e293b", font=("Yu Gothic UI", 9, "bold")).pack(side=tk.LEFT)
        self.theme_sheet_var = tk.StringVar()
        self.theme_sheet_combo = ttk.Combobox(sel_bar, textvariable=self.theme_sheet_var, state="readonly", width=18)
        self.theme_sheet_combo.pack(side=tk.LEFT, padx=(6, 6))
        self.theme_sheet_combo.bind("<<ComboboxSelected>>", lambda _e: self.on_theme_sheet_changed())

        tk.Button(sel_bar, text="＋ AIポスト作成", command=self.add_ai_post_sheet, font=("Yu Gothic UI", 8, "bold"), bg="#7c3aed", fg="#ffffff", relief=tk.FLAT, padx=8, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 4))
        tk.Button(sel_bar, text="＋ テーマ追加", command=self.add_theme_sheet, font=("Yu Gothic UI", 8, "bold"), bg="#059669", fg="#ffffff", relief=tk.FLAT, padx=8, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 4))
        tk.Button(sel_bar, text="📋 複製", command=self.duplicate_theme_sheet, font=("Yu Gothic UI", 8), bg="#334155", fg="#e2e8f0", relief=tk.FLAT, padx=8, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 4))
        tk.Button(sel_bar, text="🗑️ テーマ削除", command=self.delete_theme_sheet, font=("Yu Gothic UI", 8), bg="#7f1d1d", fg="#fecaca", relief=tk.FLAT, padx=8, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 4))
        tk.Button(sel_bar, text="🗑️ 自動ポスト削除設定", command=self.open_auto_delete_settings_modal, font=("Yu Gothic UI", 8, "bold"), bg="#9f1239", fg="#ffffff", relief=tk.FLAT, padx=8, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 4))
        tk.Button(sel_bar, text="⚙️ 再試行・スキップ・検知", command=self.open_account_settings_modal, font=("Yu Gothic UI", 8, "bold"), bg="#b45309", fg="#ffffff", relief=tk.FLAT, padx=8, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 4))
        tk.Button(sel_bar, text="🚫 AI出力NG語句", command=self.open_ai_ng_words_modal, font=("Yu Gothic UI", 8, "bold"), bg="#991b1b", fg="#ffffff", relief=tk.FLAT, padx=8, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(sel_bar, text="📊 Excelを開く", command=self.open_current_theme_excel, font=("Yu Gothic UI", 8), bg="#065f46", fg="#d1fae5", relief=tk.FLAT, padx=8, pady=4, cursor="hand2").pack(side=tk.RIGHT)
        tk.Button(sel_bar, text="🔄 Excel再読込", command=self.on_theme_sheet_changed, font=("Yu Gothic UI", 8), bg="#334155", fg="#e2e8f0", relief=tk.FLAT, padx=8, pady=4, cursor="hand2").pack(side=tk.RIGHT, padx=(0, 6))

        # Row 1: Selected Theme Settings Editor
        st_card = tk.Frame(container, bg="#1e293b", padx=10, pady=8, highlightthickness=1, highlightbackground="#334155")
        st_card.pack(fill=tk.X, pady=(0, 8))

        st_top = tk.Frame(st_card, bg="#1e293b")
        st_top.pack(fill=tk.X, pady=(0, 6))
        self.st_title_lbl = tk.Label(st_top, text="選択中テーマの設定 (1〜2行目)", fg="#38bdf8", bg="#1e293b", font=("Yu Gothic UI", 9, "bold"))
        self.st_title_lbl.pack(side=tk.LEFT)

        self.btn_reset_all_sheets = tk.Button(st_top, text="🔄 全固定テーマを一括リセット", command=lambda: self.reset_theme_status(all_sheets=True), font=("Yu Gothic UI", 8), bg="#475569", fg="#f8fafc", relief=tk.FLAT, padx=8, pady=3, cursor="hand2")
        self.btn_reset_all_sheets.pack(side=tk.RIGHT, padx=(6, 0))
        self.btn_reset_sheet = tk.Button(st_top, text="🔄 このテーマのみステータス一括リセット", command=lambda: self.reset_theme_status(all_sheets=False), font=("Yu Gothic UI", 8, "bold"), bg="#d97706", fg="#ffffff", relief=tk.FLAT, padx=8, pady=3, cursor="hand2")
        self.btn_reset_sheet.pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(st_top, text="💾 このシート設定を保存", command=self.save_current_theme_settings, font=("Yu Gothic UI", 9, "bold"), bg="#2563eb", fg="#ffffff", relief=tk.FLAT, padx=12, pady=3, cursor="hand2").pack(side=tk.RIGHT)

        st_fields = tk.Frame(st_card, bg="#1e293b")
        st_fields.pack(fill=tk.X)

        self.th_time_var = tk.StringVar()
        self.th_week_var = tk.StringVar()
        self.th_iv_var = tk.StringVar()
        self.th_mode_var = tk.StringVar()
        self.th_active_var = tk.StringVar()
        self.th_memo_var = tk.StringVar()

        for lbl, var, w in [
            ("実行時間:", self.th_time_var, 13),
            ("曜日:", self.th_week_var, 10),
            ("ポスト間隔:", self.th_iv_var, 12),
        ]:
            tk.Label(st_fields, text=lbl, fg="#cbd5e1", bg="#1e293b", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT, padx=(0, 3))
            tk.Entry(st_fields, textvariable=var, width=w, bg="#0b1220", fg="#ffffff", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#475569").pack(side=tk.LEFT, padx=(0, 10), ipady=2)

        self.th_mode_lbl = tk.Label(st_fields, text="モード:", fg="#cbd5e1", bg="#1e293b", font=("Yu Gothic UI", 9))
        self.th_mode_lbl.pack(side=tk.LEFT, padx=(0, 3))
        self.th_mode_combo = ttk.Combobox(st_fields, textvariable=self.th_mode_var, values=["1: ランダム", "0: 上から順"], state="readonly", width=13)
        self.th_mode_combo.pack(side=tk.LEFT, padx=(0, 10))

        self.th_act_lbl = tk.Label(st_fields, text="状態:", fg="#cbd5e1", bg="#1e293b", font=("Yu Gothic UI", 9))
        self.th_act_lbl.pack(side=tk.LEFT, padx=(0, 3))
        ttk.Combobox(st_fields, textvariable=self.th_active_var, values=["有効", "無効"], state="readonly", width=7).pack(side=tk.LEFT, padx=(0, 10))

        tk.Label(st_fields, text="メモ:", fg="#cbd5e1", bg="#1e293b", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT, padx=(0, 3))
        tk.Entry(st_fields, textvariable=self.th_memo_var, width=26, bg="#0b1220", fg="#cbd5e1", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#475569").pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=2)

        # AI設定専用パネル（AIポストシート選択時のみ表示）
        self.ai_fields_frame = tk.Frame(st_card, bg="#1e1b4b", padx=10, pady=8, highlightthickness=1, highlightbackground="#6d28d9")
        self.th_ai_engine_var = tk.StringVar(value="duckai")
        self.th_ai_model_var = tk.StringVar()
        self.th_ai_fallback_var = tk.StringVar()
        self.th_ai_winlink_var = tk.StringVar(value="1: ON (AI専用固定窓)")
        self.th_ai_api_var = tk.StringVar()
        self.th_ai_hashtags_var = tk.StringVar()

        ai_r1 = tk.Frame(self.ai_fields_frame, bg="#1e1b4b")
        ai_r1.pack(fill=tk.X, pady=(0, 6))

        engines = ai_post_engine.SUPPORTED_AI_ENGINES if HAS_AI_ENGINE else FALLBACK_AI_ENGINES
        tk.Label(ai_r1, text="🤖 AIエンジン(,複数可):", fg="#ddd6fe", bg="#1e1b4b", font=("Yu Gothic UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.th_ai_engine_combo = ttk.Combobox(ai_r1, textvariable=self.th_ai_engine_var, values=engines, state="normal", width=22)
        self.th_ai_engine_combo.pack(side=tk.LEFT, padx=(0, 12))

        tk.Label(ai_r1, text="AIモデル名(,複数可):", fg="#cbd5e1", bg="#1e1b4b", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT, padx=(0, 4))
        tk.Entry(ai_r1, textvariable=self.th_ai_model_var, width=22, bg="#0b1220", fg="#ffffff", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#6366f1").pack(side=tk.LEFT, padx=(0, 12), ipady=2)

        tk.Label(ai_r1, text="フォールバック候補(空=自動/off=なし):", fg="#cbd5e1", bg="#1e1b4b", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT, padx=(0, 4))
        tk.Entry(ai_r1, textvariable=self.th_ai_fallback_var, width=24, bg="#0b1220", fg="#fde68a", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#6366f1").pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=2)

        ai_r2 = tk.Frame(self.ai_fields_frame, bg="#1e1b4b")
        ai_r2.pack(fill=tk.X, pady=(0, 4))

        tk.Label(ai_r2, text="AI専用ウィンドウ連携:", fg="#ddd6fe", bg="#1e1b4b", font=("Yu Gothic UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Combobox(ai_r2, textvariable=self.th_ai_winlink_var, values=["1: ON (AI専用固定窓)", "0: OFF (API/HTTPのみ)"], state="readonly", width=22).pack(side=tk.LEFT, padx=(0, 12))

        tk.Label(ai_r2, text="AI APIキー / 接続URL(,複数可):", fg="#cbd5e1", bg="#1e1b4b", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT, padx=(0, 4))
        tk.Entry(ai_r2, textvariable=self.th_ai_api_var, width=30, bg="#0b1220", fg="#a5f3fc", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#6366f1").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10), ipady=2)

        tk.Button(ai_r2, text="✨ AIテスト生成", command=self.test_generate_ai_post_preview, font=("Yu Gothic UI", 8, "bold"), bg="#8b5cf6", fg="#ffffff", relief=tk.FLAT, padx=10, pady=3, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(ai_r2, text="🤖 AI専用固定窓を開く", command=self.launch_ai_fixed_window, font=("Yu Gothic UI", 8, "bold"), bg="#4c1d95", fg="#f5f3ff", relief=tk.FLAT, padx=10, pady=3, cursor="hand2").pack(side=tk.LEFT)

        tk.Label(
            self.ai_fields_frame,
            text="※ ①不要7種(duckai➔gemini➔venice➔plai➔deepai➔copilot➔pollinations) ➔ ②その他13種(API/ローカル/開いているタブのみ) / geminiはAPI→AI専用窓へ自動切替",
            fg="#c4b5fd", bg="#1e1b4b", font=("Yu Gothic UI", 8)
        ).pack(anchor="w")

        ai_r_tag = tk.Frame(self.ai_fields_frame, bg="#1e1b4b")
        ai_r_tag.pack(fill=tk.X, pady=(6, 0))
        tk.Label(
            ai_r_tag,
            text="🏷️ ハッシュタグ(半角#で出力 / ,区切り複数時は順番):",
            fg="#a7f3d0", bg="#1e1b4b", font=("Yu Gothic UI", 9, "bold")
        ).pack(side=tk.LEFT, padx=(0, 6))
        tk.Entry(
            ai_r_tag,
            textvariable=self.th_ai_hashtags_var,
            width=36,
            bg="#0b1220",
            fg="#6ee7b7",
            insertbackground="#ffffff",
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground="#10b981",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8), ipady=2)
        tk.Label(
            ai_r_tag,
            text="例: #〇〇,#○○（#なしでも半角#付きで出力・複数時は投稿ごとに順番で1つ付与）",
            fg="#94a3b8", bg="#1e1b4b", font=("Yu Gothic UI", 8)
        ).pack(side=tk.LEFT)

        ai_r_skip = tk.Frame(self.ai_fields_frame, bg="#1e1b4b")
        ai_r_skip.pack(fill=tk.X, pady=(6, 0))
        tk.Label(
            ai_r_skip,
            text="🔁 同一AI再試行 / ⏳ スキップ待機 / 🗄️ スキップDB / 🚫 NG語句 は専用シートへ分離:",
            fg="#fde68a", bg="#1e1b4b", font=("Yu Gothic UI", 8, "bold")
        ).pack(side=tk.LEFT, padx=(0, 8))
        tk.Button(
            ai_r_skip,
            text="⚙️ アカウント設定シートを開く",
            command=self.open_account_settings_modal,
            font=("Yu Gothic UI", 8, "bold"),
            bg="#b45309",
            fg="#ffffff",
            relief=tk.FLAT,
            padx=8,
            pady=2,
            cursor="hand2",
        ).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(
            ai_r_skip,
            text="🚫 AI出力NG語句シートを開く",
            command=self.open_ai_ng_words_modal,
            font=("Yu Gothic UI", 8, "bold"),
            bg="#991b1b",
            fg="#ffffff",
            relief=tk.FLAT,
            padx=8,
            pady=2,
            cursor="hand2",
        ).pack(side=tk.LEFT)

        ai_r3 = tk.Frame(self.ai_fields_frame, bg="#1e1b4b")
        ai_r3.pack(fill=tk.X, pady=(6, 0))
        tk.Label(
            ai_r3,
            text="📝 AIプロンプト構成（送信時は上から順に「# 項目名」で送信 ／ 空欄項目は省略）:",
            fg="#ddd6fe", bg="#1e1b4b", font=("Yu Gothic UI", 8, "bold")
        ).pack(side=tk.LEFT)
        self._ai_profile_expanded = False
        self.btn_toggle_ai_profile = tk.Button(
            ai_r3,
            text="▼ 14項目を展開表示",
            command=self.toggle_ai_profile_panel,
            font=("Yu Gothic UI", 8, "bold"),
            bg="#312e81",
            fg="#e0e7ff",
            relief=tk.FLAT,
            padx=8,
            pady=2,
            cursor="hand2",
        )
        self.btn_toggle_ai_profile.pack(side=tk.LEFT, padx=(8, 4))
        tk.Button(
            ai_r3,
            text="🎨 パステル表で全項目プロンプトを編集",
            command=self.open_ai_profile_editor_modal,
            font=("Yu Gothic UI", 8, "bold"),
            bg="#6d28d9",
            fg="#ffffff",
            relief=tk.FLAT,
            padx=10,
            pady=2,
            cursor="hand2",
        ).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(
            ai_r3,
            text="⚡ 1クリックで「投稿テーマ（切り口）」からA〜H交互展開",
            command=self.one_click_expand_ai_themes_from_prompt,
            font=("Yu Gothic UI", 8, "bold"),
            bg="#0f766e",
            fg="#ffffff",
            relief=tk.FLAT,
            padx=10,
            pady=2,
            cursor="hand2",
        ).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(
            ai_r3,
            text="🔀 貼り付けてテーマ展開",
            command=self.open_ai_theme_expander_modal,
            font=("Yu Gothic UI", 8, "bold"),
            bg="#334155",
            fg="#e2e8f0",
            relief=tk.FLAT,
            padx=8,
            pady=2,
            cursor="hand2",
        ).pack(side=tk.LEFT)

        self.ai_profile_panel = tk.Frame(self.ai_fields_frame, bg="#1e1b4b", pady=6)
        self.th_ai_profile_widgets: dict[str, tk.Text] = {}
        defs = theme_helper.AI_PROMPT_PROFILE_DEFS if HAS_THEME_HELPER else FALLBACK_AI_PROMPT_DEFS
        for col_idx in (0, 1):
            self.ai_profile_panel.columnconfigure(col_idx, weight=1)
        for idx, pdef in enumerate(defs):
            r_grid = idx // 2
            c_grid = idx % 2
            cell = tk.Frame(
                self.ai_profile_panel,
                bg="#0f172a",
                padx=6,
                pady=4,
                highlightthickness=1,
                highlightbackground="#4c1d95",
            )
            cell.grid(row=r_grid, column=c_grid, sticky="nsew", padx=(0, 6 if c_grid == 0 else 0), pady=(0, 4))
            hdr_badge = tk.Label(
                cell,
                text=f"# {pdef['label']}",
                bg=f"#{pdef['color']}",
                fg="#1e1b4b",
                font=("Yu Gothic UI", 8, "bold"),
                padx=6,
                pady=1,
            )
            hdr_badge.pack(anchor="w")
            txt_box = tk.Text(
                cell,
                height=2,
                font=("Yu Gothic UI", 8),
                bg="#0b1220",
                fg="#f8fafc",
                insertbackground="#ffffff",
                relief=tk.FLAT,
                highlightthickness=1,
                highlightbackground="#475569",
                wrap=tk.WORD,
            )
            txt_box.pack(fill=tk.X, pady=(2, 0))
            txt_box.insert("1.0", pdef["default"])
            self.th_ai_profile_widgets[pdef["key"]] = txt_box

        # Row 2: Tweets Treeview + Inline Editor
        post_card = tk.Frame(container, bg="#1e293b", padx=10, pady=8, highlightthickness=1, highlightbackground="#334155")
        post_card.pack(fill=tk.BOTH, expand=True)

        p_cols = ("no", "text", "ptime", "img", "status", "del_time", "dt")
        tree_wrap = tk.Frame(post_card, bg="#1e293b")
        tree_wrap.pack(fill=tk.BOTH, expand=True, pady=(0, 8))
        self.post_tree = ttk.Treeview(tree_wrap, columns=p_cols, show="headings", height=8)
        for cid, lbl, w in [
            ("no", "No", 45),
            ("text", "ツイート文章", 390),
            ("ptime", "投稿時間", 100),
            ("img", "画像パス", 150),
            ("status", "ステータス", 85),
            ("del_time", "削除時間", 85),
            ("dt", "投稿日時", 140),
        ]:
            self.post_tree.heading(cid, text=lbl)
            self.post_tree.column(cid, width=w, anchor=tk.CENTER if cid in ("no", "ptime", "status", "del_time", "dt") else tk.W)
        py_scr = ttk.Scrollbar(tree_wrap, orient=tk.VERTICAL, command=self.post_tree.yview)
        self.post_tree.configure(yscrollcommand=py_scr.set)
        self.post_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        py_scr.pack(side=tk.RIGHT, fill=tk.Y)
        self.post_tree.bind("<<TreeviewSelect>>", self.on_select_post_row)

        # Inline Post Form
        edit_box = tk.Frame(post_card, bg="#0f172a", padx=10, pady=8, highlightthickness=1, highlightbackground="#334155")
        edit_box.pack(fill=tk.X)

        left_edit = tk.Frame(edit_box, bg="#0f172a")
        left_edit.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        self.post_text_lbl = tk.Label(left_edit, text="ツイート文章（改行可・スピンタックス {A|B} 対応）:", fg="#cbd5e1", bg="#0f172a", font=("Yu Gothic UI", 8, "bold"))
        self.post_text_lbl.pack(anchor="w")
        self.post_text_widget = tk.Text(
            left_edit, height=3, font=("Yu Gothic UI", 9),
            bg="#0b1220", fg="#ffffff", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#475569"
        )
        self.post_text_widget.pack(fill=tk.X, pady=(2, 0))

        right_edit = tk.Frame(edit_box, bg="#0f172a")
        right_edit.pack(side=tk.RIGHT, fill=tk.Y)

        r1 = tk.Frame(right_edit, bg="#0f172a")
        r1.pack(fill=tk.X, pady=(0, 4))
        self.post_ptime_var = tk.StringVar()
        self.post_status_var = tk.StringVar(value="pending")
        self.post_del_var = tk.StringVar()
        self.post_img_var = tk.StringVar()

        tk.Label(r1, text="投稿時間(例 7～10 / 空=随時):", fg="#cbd5e1", bg="#0f172a", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
        tk.Entry(r1, textvariable=self.post_ptime_var, width=14, bg="#0b1220", fg="#fbbf24", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#475569").pack(side=tk.LEFT, padx=(4, 8), ipady=2)
        self.post_status_lbl = tk.Label(r1, text="ステータス:", fg="#cbd5e1", bg="#0f172a", font=("Yu Gothic UI", 8))
        self.post_status_lbl.pack(side=tk.LEFT)
        self.post_status_combo = ttk.Combobox(r1, textvariable=self.post_status_var, values=["pending", "posted", "skipped"], state="readonly", width=9)
        self.post_status_combo.pack(side=tk.LEFT, padx=(4, 8))
        tk.Label(r1, text="削除時間(例 30分/10秒):", fg="#fda4af", bg="#0f172a", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
        tk.Entry(r1, textvariable=self.post_del_var, width=10, bg="#0b1220", fg="#fda4af", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#9f1239").pack(side=tk.LEFT, padx=(4, 0), ipady=2)

        r2 = tk.Frame(right_edit, bg="#0f172a")
        r2.pack(fill=tk.X, pady=(0, 6))
        tk.Label(r2, text="画像パス:", fg="#cbd5e1", bg="#0f172a", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
        tk.Entry(r2, textvariable=self.post_img_var, width=28, bg="#0b1220", fg="#e2e8f0", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#475569").pack(side=tk.LEFT, padx=(4, 4), ipady=2)
        tk.Button(r2, text="📄画像", command=lambda: self._browse_post_image(folder=False), bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=6, pady=2, cursor="hand2").pack(side=tk.LEFT, padx=(0, 3))
        tk.Button(r2, text="📁フォルダ", command=lambda: self._browse_post_image(folder=True), bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=6, pady=2, cursor="hand2").pack(side=tk.LEFT)

        r3 = tk.Frame(right_edit, bg="#0f172a")
        r3.pack(fill=tk.X)
        tk.Button(r3, text="＋ 新規行追加", command=self.add_post_row, bg="#10b981", fg="#052e16", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(r3, text="💾 選択行を更新", command=self.update_post_row, bg="#2563eb", fg="#ffffff", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(r3, text="🗑️ 選択行を削除", command=self.delete_post_row, bg="#7f1d1d", fg="#fecaca", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT)

    def _get_current_theme_excel_path(self) -> str | None:
        fname = self.theme_acc_var.get().strip()
        if not fname:
            return None
        p = os.path.join(self.app_dir, fname)
        return p if os.path.exists(p) else None

    def refresh_theme_account_list(self):
        if not hasattr(self, "theme_acc_combo"):
            return
        self._dirty_tabs.discard("themes")
        files = []
        for path in sorted(glob.glob(os.path.join(self.app_dir, "*.xlsx"))):
            fn = os.path.basename(path)
            if fn.startswith("~$") or "アカウント情報" in fn or "dm_targets" in fn:
                continue
            files.append(fn)
        self.theme_acc_combo["values"] = files
        cur = self.theme_acc_var.get()
        if files and cur not in files:
            self.theme_acc_var.set(files[0])
            self.on_theme_account_changed()
        elif cur in files:
            self.on_theme_account_changed()
        elif not files:
            self.theme_acc_var.set("")
            self.theme_sheet_combo["values"] = []
            self.theme_sheet_var.set("")

    def on_theme_account_changed(self):
        ex_path = self._get_current_theme_excel_path()
        if not ex_path or not HAS_OPENPYXL:
            self.theme_sheet_combo["values"] = []
            self.theme_sheet_var.set("")
            return
        wb = None
        try:
            wb = openpyxl.load_workbook(ex_path, data_only=True, read_only=True)
            sheets = [s for s in wb.sheetnames if s not in LEGACY_IGNORED_SHEETS]
        except Exception as e:
            self.append_log(f"⚠️ Excelシート一覧読込エラー: {e}\n")
            return
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

        self.theme_sheet_combo["values"] = sheets
        if sheets:
            cur_s = self.theme_sheet_var.get()
            if cur_s not in sheets:
                self.theme_sheet_var.set(sheets[0])
            self.on_theme_sheet_changed()
        else:
            self.theme_sheet_var.set("")

    def on_theme_sheet_changed(self):
        ex_path = self._get_current_theme_excel_path()
        sname = self.theme_sheet_var.get().strip()
        if not ex_path or not sname or not HAS_OPENPYXL:
            return
        try:
            sheets_map = self._read_excel_sheets_fast(ex_path, target_sheet=sname)
            if sname not in sheets_map:
                return
            rows = sheets_map[sname]
            is_ai = self._is_ai_rows_fast(rows, sname)
            self._is_current_ai_sheet = is_ai

            if is_ai:
                defs = theme_helper.AI_PROMPT_PROFILE_DEFS if HAS_THEME_HELPER else FALLBACK_AI_PROMPT_DEFS
                default_st = {
                    "time_range": "0:00-0:00",
                    "weekdays": "毎日",
                    "interval": "120~360分",
                    "active": "有効",
                    "memo": theme_helper.DEFAULT_AI_MEMO if HAS_THEME_HELPER else "",
                }
                settings, tweets = self._parse_ai_rows_fast(rows, default_st)
                self._custom_profile_rows_cache = settings.get("_custom_profile_rows")

                self.st_title_lbl.config(text="🤖 AIポスト専用設定（固定ポストとは完全分離 / 0:上から順 でA→H→A自動ループ可）", fg="#c4b5fd")
                if not self.th_mode_lbl.winfo_ismapped():
                    self.th_mode_lbl.pack(side=tk.LEFT, padx=(0, 3), before=self.th_act_lbl)
                    self.th_mode_combo.pack(side=tk.LEFT, padx=(0, 10), before=self.th_act_lbl)
                self.btn_reset_all_sheets.pack_forget()
                self.btn_reset_sheet.config(text="🔄 生成日時リセット(1行目から再開)")
                if not self.btn_reset_sheet.winfo_ismapped():
                    self.btn_reset_sheet.pack(side=tk.RIGHT, padx=(6, 0))
                if not self.ai_fields_frame.winfo_ismapped():
                    self.ai_fields_frame.pack(fill=tk.X, pady=(8, 0))

                self.th_mode_var.set(settings.get("mode", "1: ランダム"))
                self.th_ai_engine_var.set(settings.get("ai_engine", "duckai"))
                self.th_ai_model_var.set(settings.get("ai_model", ""))
                self.th_ai_fallback_var.set(settings.get("ai_fallback", ""))
                self.th_ai_winlink_var.set(
                    "0: OFF (API/HTTPのみ)" if str(settings.get("ai_window_link", "1")).strip() == "0" else "1: ON (AI専用固定窓)"
                )
                self.th_ai_api_var.set(settings.get("ai_api_or_url", ""))
                self.th_ai_hashtags_var.set(settings.get("ai_hashtags", ""))
                for pdef in defs:
                    k = pdef["key"]
                    w = self.th_ai_profile_widgets.get(k)
                    if w is not None:
                        w.delete("1.0", tk.END)
                        w.insert("1.0", settings.get(k, ""))

                self.post_tree.heading("text", text="AIプロンプト / 個別テーマ指示文")
                self.post_tree.heading("status", text="有効/無効")
                self.post_tree.heading("dt", text="最終生成日時")
                self.post_text_lbl.config(text="AI個別テーマ指示文（空欄時は上の「ポスト作成指示」を使用）:")
                self.post_status_lbl.config(text="有効/無効:")
                self.post_status_combo.config(values=["有効", "無効"])
                self.post_status_var.set("有効")
            else:
                self._custom_profile_rows_cache = None
                default_st = {
                    "time_range": "0:00-0:00",
                    "weekdays": "毎日",
                    "interval": "120~360分",
                    "mode": "1: ランダム",
                    "active": "有効",
                    "memo": theme_helper.DEFAULT_MEMO if HAS_THEME_HELPER else "",
                }
                settings, tweets = self._parse_theme_rows_fast(rows, default_st)

                self.st_title_lbl.config(text="選択中テーマの設定 (1〜2行目)", fg="#38bdf8")
                self.ai_fields_frame.pack_forget()
                if not self.th_mode_lbl.winfo_ismapped():
                    self.th_mode_lbl.pack(side=tk.LEFT, padx=(0, 3), before=self.th_act_lbl)
                    self.th_mode_combo.pack(side=tk.LEFT, padx=(0, 10), before=self.th_act_lbl)
                self.btn_reset_sheet.config(text="🔄 このテーマのみステータス一括リセット")
                if not self.btn_reset_all_sheets.winfo_ismapped():
                    self.btn_reset_all_sheets.pack(side=tk.RIGHT, padx=(6, 0))
                if not self.btn_reset_sheet.winfo_ismapped():
                    self.btn_reset_sheet.pack(side=tk.RIGHT, padx=(6, 0))

                self.th_mode_var.set(settings.get("mode", "1: ランダム"))
                self.post_tree.heading("text", text="ツイート文章")
                self.post_tree.heading("status", text="ステータス")
                self.post_tree.heading("dt", text="投稿日時")
                self.post_text_lbl.config(text="ツイート文章（改行可・スピンタックス {A|B} 対応）:")
                self.post_status_lbl.config(text="ステータス:")
                self.post_status_combo.config(values=["pending", "posted", "skipped"])
                self.post_status_var.set("pending")

            self.th_time_var.set(settings.get("time_range", "0:00-0:00"))
            self.th_week_var.set(settings.get("weekdays", "毎日"))
            self.th_iv_var.set(settings.get("interval", "120~360分"))
            self.th_active_var.set(settings.get("active", "有効"))
            self.th_memo_var.set(settings.get("memo", ""))
            self.post_del_var.set("")

            self._theme_tweets_cache = tweets
            self._selected_post_index = None
            children = self.post_tree.get_children()
            if children:
                self.post_tree.delete(*children)
            default_row_st = "有効" if is_ai else "pending"
            for idx, t in enumerate(tweets):
                preview_txt = t["text"].replace("\n", " ⏎ ")
                if len(preview_txt) > 70:
                    preview_txt = preview_txt[:70] + "..."
                self.post_tree.insert(
                    "", tk.END, iid=str(idx),
                    values=(
                        t.get("no") or (idx + 1),
                        preview_txt,
                        t.get("post_time", ""),
                        t.get("image", ""),
                        t.get("status") or default_row_st,
                        t.get("delete_time", ""),
                        t.get("posted_at", ""),
                    ),
                )
        except Exception as e:
            messagebox.showerror("読込エラー", f"シート「{sname}」の読み込みに失敗しました:\n{e}")

    def _save_theme_sheet_back(self, settings: dict, tweets: list[dict]) -> bool:
        ex_path = self._get_current_theme_excel_path()
        sname = self.theme_sheet_var.get().strip()
        if not ex_path or not sname or not HAS_OPENPYXL:
            return False
        try:
            wb = openpyxl.load_workbook(ex_path)
            if sname not in wb.sheetnames:
                wb.create_sheet(title=sname)
            ws = wb[sname]
            if self._is_current_ai_sheet:
                if HAS_THEME_HELPER:
                    theme_helper._apply_ai_sheet_design(ws, settings, tweets)
                else:
                    ws.cell(1, 4, "投稿モード")
                    ws.cell(1, 5, "有効/無効")
                    ws.cell(1, 6, "メモ")
                    ws.cell(2, 1, settings.get("time_range", "0:00-0:00"))
                    ws.cell(2, 2, settings.get("weekdays", "毎日"))
                    ws.cell(2, 3, settings.get("interval", "120~360分"))
                    ws.cell(2, 4, settings.get("mode", "1: ランダム"))
                    ws.cell(2, 5, settings.get("active", "有効"))
                    ws.cell(2, 6, settings.get("memo", ""))
                    ws.cell(4, 1, settings.get("ai_engine", "duckai"))
                    ws.cell(4, 2, settings.get("ai_model", ""))
                    ws.cell(4, 3, settings.get("ai_fallback", ""))
                    ws.cell(4, 4, settings.get("ai_window_link", "1"))
                    ws.cell(4, 5, settings.get("ai_api_or_url", ""))
                    ws.cell(3, 6, "ハッシュタグ(半角#出力 / ,複数時は順番)")
                    ws.cell(4, 6, settings.get("ai_hashtags", ""))
                    custom_rows = settings.get("_custom_profile_rows")
                    if isinstance(custom_rows, list) and custom_rows:
                        for idx_p, item in enumerate(custom_rows):
                            r_idx = 7 + idx_p
                            ws.cell(r_idx, 1, item.get("label", ""))
                            ws.cell(r_idx, 2, item.get("value", ""))
                    else:
                        for idx_p, pdef in enumerate(FALLBACK_AI_PROMPT_DEFS):
                            r_idx = 7 + idx_p
                            ws.cell(r_idx, 1, pdef["label"])
                            ws.cell(r_idx, 2, settings.get(pdef["key"], ""))
            else:
                if HAS_THEME_HELPER:
                    theme_helper._apply_theme_sheet_design(ws, settings, tweets)
                else:
                    ws.cell(2, 1, settings.get("time_range", "0:00-0:00"))
                    ws.cell(2, 2, settings.get("weekdays", "毎日"))
                    ws.cell(2, 3, settings.get("interval", "120~360分"))
                    ws.cell(2, 4, settings.get("mode", "1: ランダム"))
                    ws.cell(2, 5, settings.get("active", "有効"))
            wb.save(ex_path)
            self.on_theme_sheet_changed()
            self.refresh_dashboard()
            return True
        except PermissionError:
            messagebox.showerror("保存エラー", f"「{os.path.basename(ex_path)}」が Excel で開かれています。\nExcel を閉じてから再度お試しください。")
            return False
        except Exception as e:
            messagebox.showerror("保存エラー", f"保存に失敗しました:\n{e}")
            return False

    def _collect_theme_settings_from_ui(self) -> dict:
        if self._is_current_ai_sheet:
            win_raw = self.th_ai_winlink_var.get().strip()
            win_val = "0" if win_raw.startswith("0") else "1"
            res = {
                "time_range": self.th_time_var.get().strip() or "0:00-0:00",
                "weekdays": self.th_week_var.get().strip() or "毎日",
                "interval": self.th_iv_var.get().strip() or "120~360分",
                "mode": self.th_mode_var.get().strip() or "1: ランダム",
                "active": self.th_active_var.get().strip() or "有効",
                "memo": self.th_memo_var.get().strip() or (theme_helper.DEFAULT_AI_MEMO if HAS_THEME_HELPER else ""),
                "ai_engine": self.th_ai_engine_var.get().strip().lower() or "duckai",
                "ai_model": self.th_ai_model_var.get().strip(),
                "ai_fallback": self.th_ai_fallback_var.get().strip(),
                "ai_window_link": win_val,
                "ai_api_or_url": self.th_ai_api_var.get().strip(),
                "ai_hashtags": self.th_ai_hashtags_var.get().strip(),
            }
            defs = theme_helper.AI_PROMPT_PROFILE_DEFS if HAS_THEME_HELPER else FALLBACK_AI_PROMPT_DEFS
            for pdef in defs:
                k = pdef["key"]
                w = self.th_ai_profile_widgets.get(k)
                res[k] = w.get("1.0", tk.END).rstrip("\n") if w is not None else pdef["default"]

            if isinstance(self._custom_profile_rows_cache, list) and self._custom_profile_rows_cache:
                lbl_map: dict[str, str] = {}
                for num_idx, pdef in enumerate(defs):
                    nl = normalize_text(pdef["label"])
                    cl = re.sub(r"^\d+[\.．\s]*", "", nl).strip()
                    lbl_map[nl] = pdef["key"]
                    lbl_map[cl] = pdef["key"]
                    lbl_map[f"{num_idx:02d}. {cl}"] = pdef["key"]
                lbl_map.update({
                    "01. アカウントの役割・発信目的": "ai_role",
                    "アカウントの役割・発信目的": "ai_role",
                    "02. キャラクター設定": "ai_persona",
                    "キャラクター設定": "ai_persona",
                    "04. ターゲット層・読者心理": "ai_target_audience",
                    "ターゲット層・読者心理": "ai_target_audience",
                    "05. 発信する専門知識・前提情報": "ai_knowledge",
                    "発信する専門知識・前提情報": "ai_knowledge",
                    "06. 投稿の目的・役割": "ai_post_purpose",
                    "投稿の目的・役割": "ai_post_purpose",
                    "07. 投稿テーマ・カテゴリー": "ai_post_theme",
                    "投稿テーマ・カテゴリー": "ai_post_theme",
                    "09. 投稿作成ルール・構成": "ai_main_prompt",
                    "投稿作成ルール・構成": "ai_main_prompt",
                    "10. 口調・文体ルール": "ai_tone_rules",
                    "12. CTA・読者への行動設計": "ai_post_goal",
                    "CTA・読者への行動設計": "ai_post_goal",
                    "14. NGルール": "ai_ng_rules",
                    "15. 出力ルール": "ai_output_rules",
                })
                preserved = []
                for item in self._custom_profile_rows_cache:
                    raw_lbl = str(item.get("label") or "")
                    nl = normalize_text(raw_lbl).lstrip("#").strip()
                    cl = re.sub(r"^\d+[\.．\s]*", "", nl).strip()
                    mapped_k = lbl_map.get(nl) or lbl_map.get(cl)
                    new_val = res.get(mapped_k, item.get("value", "")) if mapped_k else item.get("value", "")
                    preserved.append({"label": raw_lbl, "value": new_val, "desc": item.get("desc", "")})
                res["_custom_profile_rows"] = preserved
            return res
        return {
            "time_range": self.th_time_var.get().strip() or "0:00-0:00",
            "weekdays": self.th_week_var.get().strip() or "毎日",
            "interval": self.th_iv_var.get().strip() or "120~360分",
            "mode": self.th_mode_var.get().strip() or "1: ランダム",
            "active": self.th_active_var.get().strip() or "有効",
            "memo": self.th_memo_var.get().strip() or (theme_helper.DEFAULT_MEMO if HAS_THEME_HELPER else ""),
        }

    def open_auto_delete_settings_modal(self):
        ex_path = self._get_current_theme_excel_path()
        if not ex_path or not HAS_OPENPYXL:
            messagebox.showwarning("選択確認", "先に対象アカウントのExcelファイルを選択してください。")
            return
        if not HAS_THEME_HELPER or not hasattr(theme_helper, "load_auto_delete_settings"):
            messagebox.showerror("機能不足", "update_themes_excel.py に自動削除設定機能が見つかりません。")
            return

        rows_data = theme_helper.load_auto_delete_settings(ex_path)
        by_kind = {r.get("kind"): dict(r) for r in rows_data}
        fixed_row = by_kind.get("fixed", dict(theme_helper.DEFAULT_AUTO_DELETE_ROWS[0]))
        ai_row = by_kind.get("ai", dict(theme_helper.DEFAULT_AUTO_DELETE_ROWS[1]))

        win = tk.Toplevel(self.root)
        win.title(f"🗑️ 自動ポスト削除設定 ({os.path.basename(ex_path)})")
        win.geometry("880x360")
        win.configure(bg="#0f172a")
        win.transient(self.root)
        win.grab_set()

        tk.Label(
            win,
            text=f"「{os.path.basename(ex_path)}」の『自動削除設定』シートを編集（固定ポスト / AIポスト）",
            fg="#f8fafc",
            bg="#0f172a",
            font=("Yu Gothic UI", 10, "bold"),
            padx=14,
            pady=10,
        ).pack(anchor="w")

        tk.Label(
            win,
            text="※ 固定ポスト各行に個別の「削除時間」(例: 30分 / 10秒 / 1時間) が入っている場合は行の指定が優先され、空欄時に以下の「固定ポスト自動削除」が使われます。",
            fg="#fda4af",
            bg="#0f172a",
            font=("Yu Gothic UI", 8),
            padx=14,
        ).pack(anchor="w", pady=(0, 8))

        grid_fr = tk.Frame(win, bg="#1e293b", padx=10, pady=10, highlightthickness=1, highlightbackground="#475569")
        grid_fr.pack(fill=tk.X, padx=14, pady=(0, 10))

        hdr_specs = [
            ("自動削除アクション", "#1e293b", 18),
            ("対象説明", "#1e293b", 36),
            ("自動削除\n(1=ON/0=OFF)", "#9f1239", 14),
            ("削除までの\n最小時間", "#0f766e", 11),
            ("削除までの\n最大時間", "#0f766e", 11),
            ("1回の最大\n削除件数(0=全件)", "#0369a1", 15),
            ("時間単位\n(分/秒/時間)", "#b45309", 12),
        ]
        for c_i, (h_txt, bg_c, _w) in enumerate(hdr_specs):
            tk.Label(
                grid_fr, text=h_txt, bg=bg_c, fg="#ffffff",
                font=("Yu Gothic UI", 8, "bold"), padx=6, pady=6, relief=tk.SOLID, bd=1, justify="center"
            ).grid(row=0, column=c_i, sticky="nsew")

        row_vars: dict[str, dict] = {}
        for r_i, item in enumerate([fixed_row, ai_row], start=1):
            kind = item["kind"]
            v_on = tk.StringVar(value=str(item.get("enabled", 0)))
            v_min = tk.StringVar(value=str(item.get("min_time", 30)))
            v_max = tk.StringVar(value=str(item.get("max_time", 60)))
            v_cnt = tk.StringVar(value=str(item.get("max_count", 0)))
            v_unit = tk.StringVar(value=str(item.get("unit", "分")))
            row_vars[kind] = {
                "meta": item,
                "enabled": v_on,
                "min_time": v_min,
                "max_time": v_max,
                "max_count": v_cnt,
                "unit": v_unit,
            }
            tk.Label(
                grid_fr, text=item["action"], bg="#f8fafc", fg="#0f172a",
                font=("Yu Gothic UI", 9, "bold"), padx=6, pady=8, relief=tk.SOLID, bd=1
            ).grid(row=r_i, column=0, sticky="nsew")
            tk.Label(
                grid_fr, text=item["description"], bg="#ffffff", fg="#334155",
                font=("Yu Gothic UI", 8), padx=6, pady=8, wraplength=240, justify="left", relief=tk.SOLID, bd=1
            ).grid(row=r_i, column=1, sticky="nsew")

            c_on_wrap = tk.Frame(grid_fr, bg="#fce7f3", padx=4, pady=6, relief=tk.SOLID, bd=1)
            c_on_wrap.grid(row=r_i, column=2, sticky="nsew")
            ttk.Combobox(c_on_wrap, textvariable=v_on, values=["1", "0"], state="readonly", width=6, justify="center").pack(expand=True)

            for col_idx, var, bg_c in [
                (3, v_min, "#ecfdf5"),
                (4, v_max, "#ecfdf5"),
                (5, v_cnt, "#f0f9ff"),
            ]:
                wrap = tk.Frame(grid_fr, bg=bg_c, padx=4, pady=6, relief=tk.SOLID, bd=1)
                wrap.grid(row=r_i, column=col_idx, sticky="nsew")
                tk.Entry(wrap, textvariable=var, width=8, justify="center", font=("Yu Gothic UI", 9, "bold"), bg="#ffffff", fg="#0f172a").pack(expand=True)

            u_wrap = tk.Frame(grid_fr, bg="#fef3c7", padx=4, pady=6, relief=tk.SOLID, bd=1)
            u_wrap.grid(row=r_i, column=6, sticky="nsew")
            ttk.Combobox(u_wrap, textvariable=v_unit, values=["分", "秒", "時間"], state="readonly", width=7, justify="center").pack(expand=True)

        foot = tk.Frame(win, bg="#0f172a", padx=14, pady=10)
        foot.pack(fill=tk.X)

        def _save_del():
            try:
                out_rows = []
                for kind_k in ("fixed", "ai"):
                    rv = row_vars[kind_k]
                    meta = dict(rv["meta"])
                    meta["enabled"] = 1 if rv["enabled"].get().strip() == "1" else 0
                    mn = max(0, int(float(rv["min_time"].get().strip() or "0")))
                    mx = max(mn, int(float(rv["max_time"].get().strip() or str(mn))))
                    cnt = max(0, int(float(rv["max_count"].get().strip() or "0")))
                    meta["min_time"] = mn
                    meta["max_time"] = mx
                    meta["max_count"] = cnt
                    meta["unit"] = rv["unit"].get().strip() or "分"
                    out_rows.append(meta)
                theme_helper.save_auto_delete_settings(ex_path, out_rows)
                self.append_log(f"🗑️ [{os.path.basename(ex_path)}] の自動削除設定シートを保存しました。\n")
                messagebox.showinfo("保存完了", f"「{os.path.basename(ex_path)}」の自動削除設定を保存しました。", parent=win)
                win.destroy()
            except PermissionError:
                messagebox.showerror("保存エラー", f"「{os.path.basename(ex_path)}」をExcelで閉じてから保存してください。", parent=win)
            except Exception as exc:
                messagebox.showerror("保存エラー", str(exc), parent=win)

        tk.Button(foot, text="💾 保存して閉じる", command=_save_del, bg="#10b981", fg="#052e16", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=16, pady=6, cursor="hand2").pack(side=tk.RIGHT, padx=(8, 0))
        tk.Button(foot, text="キャンセル", command=win.destroy, bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6, cursor="hand2").pack(side=tk.RIGHT)

    def open_account_settings_modal(self):
        ex_path = self._get_current_theme_excel_path()
        if not ex_path or not HAS_OPENPYXL:
            messagebox.showwarning("選択確認", "先に対象アカウントのExcelファイルを選択してください。")
            return
        if not HAS_THEME_HELPER or not hasattr(theme_helper, "load_account_settings"):
            messagebox.showerror("機能不足", "update_themes_excel.py にアカウント設定機能が見つかりません。")
            return

        cfg = theme_helper.load_account_settings(ex_path)

        win = tk.Toplevel(self.root)
        win.title(f"⚙️ アカウント設定 - 検知・再試行・スキップ ({os.path.basename(ex_path)})")
        win.geometry("1040x640")
        win.configure(bg="#0f172a")
        win.transient(self.root)
        win.grab_set()

        tk.Label(
            win,
            text=f"「{os.path.basename(ex_path)}」の『アカウント設定』シートを編集（検知・ログアウト対策 / AI再試行・スキップ時動作）",
            fg="#f8fafc",
            bg="#0f172a",
            font=("Yu Gothic UI", 10, "bold"),
            padx=14,
            pady=10,
        ).pack(anchor="w")

        cv_wrap = tk.Frame(win, bg="#0f172a")
        cv_wrap.pack(fill=tk.BOTH, expand=True, padx=14, pady=(0, 8))
        cv = tk.Canvas(cv_wrap, bg="#0f172a", highlightthickness=0)
        sb = ttk.Scrollbar(cv_wrap, orient=tk.VERTICAL, command=cv.yview)
        inner = tk.Frame(cv, bg="#0f172a")
        inner.bind("<Configure>", lambda _e: cv.configure(scrollregion=cv.bbox("all")))
        win_id = cv.create_window((0, 0), window=inner, anchor="nw")
        cv.bind("<Configure>", lambda e: cv.itemconfigure(win_id, width=e.width))
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        field_vars: dict[str, tk.StringVar] = {}

        def _render_section(title_txt: str, banner_bg: str, hdr1: str, hdr2: str, hdr2_bg: str, defs: list[dict], kind: str):
            sec = tk.Frame(inner, bg="#1e293b", padx=8, pady=8, highlightthickness=1, highlightbackground="#475569")
            sec.pack(fill=tk.X, pady=(0, 10))
            sec.columnconfigure(0, minsize=270)
            sec.columnconfigure(1, minsize=140)
            sec.columnconfigure(2, weight=1)

            tk.Label(
                sec, text=title_txt, bg=banner_bg, fg="#ffffff",
                font=("Yu Gothic UI", 9, "bold"), anchor="w", padx=8, pady=5, relief=tk.SOLID, bd=1
            ).grid(row=0, column=0, columnspan=3, sticky="nsew")

            for ci, (htxt, hbg) in enumerate([(hdr1, "#1e293b"), (hdr2, hdr2_bg), ("機能の説明・動作仕様", "#1e293b")]):
                tk.Label(
                    sec, text=htxt, bg=hbg, fg="#ffffff",
                    font=("Yu Gothic UI", 8, "bold"), anchor="e" if ci == 1 else "w", padx=8, pady=5, relief=tk.SOLID, bd=1
                ).grid(row=1, column=ci, sticky="nsew")

            for idx_d, d in enumerate(defs, start=2):
                k = d["key"]
                d_type = d["type"]
                raw_v = cfg.get(k, d["default"])
                if d_type == "flag":
                    init_s = "0=OFF" if str(raw_v).strip() in ("0", "0=OFF", "off", "false", "無効") else "1=ON"
                elif d_type == "float":
                    f_val = float(raw_v or 0)
                    init_s = str(int(f_val)) if f_val.is_integer() else str(f_val)
                else:
                    init_s = str(int(float(raw_v or 3)))
                var = tk.StringVar(value=init_s)
                field_vars[k] = var

                lbl_bg = d.get("label_bg", "#ffffff")
                val_bg = d.get("val_bg", "#fef3c7")
                tk.Label(
                    sec, text=d["label"], bg=lbl_bg, fg="#0f172a",
                    font=("Yu Gothic UI", 8, "bold"), anchor="w", padx=8, pady=6, relief=tk.SOLID, bd=1
                ).grid(row=idx_d, column=0, sticky="nsew")

                val_fr = tk.Frame(sec, bg=val_bg, padx=6, pady=4, relief=tk.SOLID, bd=1)
                val_fr.grid(row=idx_d, column=1, sticky="nsew")
                if d_type == "flag":
                    ttk.Combobox(val_fr, textvariable=var, values=["1=ON", "0=OFF"], state="readonly", width=10, justify="center").pack(expand=True)
                else:
                    tk.Entry(val_fr, textvariable=var, width=10, justify="right", font=("Yu Gothic UI", 9, "bold"), bg="#ffffff", fg="#0f172a").pack(expand=True)

                tk.Label(
                    sec, text=d["desc"], bg="#ffffff", fg="#334155",
                    font=("Yu Gothic UI", 8), anchor="w", justify="left", wraplength=540, padx=8, pady=6, relief=tk.SOLID, bd=1
                ).grid(row=idx_d, column=2, sticky="nsew")

        _render_section(
            "【検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）】",
            "#1e1b4b",
            "検知対策項目",
            "設定値 (1=ON/0=OFF)",
            "#312e81",
            [dict(x, label_bg="#f5f3ff", val_bg="#f8fafc" if i < 3 else "#fffbeb") for i, x in enumerate(theme_helper.DETECTION_COUNTERMEASURE_DEFS)],
            "detection",
        )
        _render_section(
            "【AI生成・スキップ時動作設定（再試行回数・スキップ時待機時間・DB登録）】",
            "#9a3412",
            "スキップ・再試行項目",
            "設定値",
            "#9a3412",
            [dict(x, label_bg="#fffbeb", val_bg="#fef2f2" if x["key"] == "ai_ng_check_enabled" else "#fef3c7") for x in theme_helper.AI_SKIP_SETTING_DEFS],
            "ai_skip",
        )

        foot = tk.Frame(win, bg="#0f172a", padx=14, pady=10)
        foot.pack(fill=tk.X)

        def _save_acc_cfg():
            try:
                out_cfg = {}
                for d in theme_helper.DETECTION_COUNTERMEASURE_DEFS + theme_helper.AI_SKIP_SETTING_DEFS:
                    k = d["key"]
                    raw_s = field_vars[k].get().strip()
                    if d["type"] == "flag":
                        out_cfg[k] = 0 if raw_s.startswith("0") else 1
                    elif d["type"] == "float":
                        out_cfg[k] = max(0.0, float(raw_s or "0"))
                    else:
                        out_cfg[k] = max(1, min(10, int(float(raw_s or "3"))))
                if out_cfg["ai_skip_wait_max"] < out_cfg["ai_skip_wait_min"]:
                    out_cfg["ai_skip_wait_max"] = out_cfg["ai_skip_wait_min"]
                theme_helper.save_account_settings(ex_path, out_cfg)
                self.append_log(f"⚙️ [{os.path.basename(ex_path)}] のアカウント設定（検知・再試行・スキップ）を保存しました。\n")
                messagebox.showinfo("保存完了", f"「{os.path.basename(ex_path)}」のアカウント設定を保存しました。", parent=win)
                win.destroy()
            except PermissionError:
                messagebox.showerror("保存エラー", f"「{os.path.basename(ex_path)}」をExcelで閉じてから保存してください。", parent=win)
            except Exception as exc:
                messagebox.showerror("保存エラー", str(exc), parent=win)

        tk.Button(foot, text="💾 保存して閉じる", command=_save_acc_cfg, bg="#10b981", fg="#052e16", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=16, pady=6, cursor="hand2").pack(side=tk.RIGHT, padx=(8, 0))
        tk.Button(foot, text="キャンセル", command=win.destroy, bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6, cursor="hand2").pack(side=tk.RIGHT)

    def open_ai_ng_words_modal(self):
        ex_path = self._get_current_theme_excel_path()
        if not ex_path or not HAS_OPENPYXL:
            messagebox.showwarning("選択確認", "先に対象アカウントのExcelファイルを選択してください。")
            return
        if not HAS_THEME_HELPER or not hasattr(theme_helper, "load_ai_ng_words"):
            messagebox.showerror("機能不足", "update_themes_excel.py にAI出力NG語句機能が見つかりません。")
            return

        rows_data = [dict(r) for r in theme_helper.load_ai_ng_words(ex_path)]

        win = tk.Toplevel(self.root)
        win.title(f"🚫 AI出力NG語句設定 ({os.path.basename(ex_path)})")
        win.geometry("820x540")
        win.configure(bg="#0f172a")
        win.transient(self.root)
        win.grab_set()

        tk.Label(
            win,
            text=f"「{os.path.basename(ex_path)}」の『AI出力NG語句』シートを編集（含まれたら同一AI再試行後にスキップ）",
            fg="#f8fafc",
            bg="#0f172a",
            font=("Yu Gothic UI", 10, "bold"),
            padx=14,
            pady=10,
        ).pack(anchor="w")

        tv_wrap = tk.Frame(win, bg="#1e293b", padx=10, pady=8, highlightthickness=1, highlightbackground="#475569")
        tv_wrap.pack(fill=tk.BOTH, expand=True, padx=14, pady=(0, 8))

        tv = ttk.Treeview(tv_wrap, columns=("word", "enabled", "memo"), show="headings", height=12)
        tv.heading("word", text="NG語句（AI出力に含まれたらスキップ）")
        tv.heading("enabled", text="有効(1=ON/0=OFF)")
        tv.heading("memo", text="メモ・備考")
        tv.column("word", width=320, anchor=tk.W)
        tv.column("enabled", width=130, anchor=tk.CENTER)
        tv.column("memo", width=290, anchor=tk.W)
        sb = ttk.Scrollbar(tv_wrap, orient=tk.VERTICAL, command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        v_word = tk.StringVar()
        v_en = tk.StringVar(value="1=ON")
        v_memo = tk.StringVar()

        def _refresh_tv():
            for ch in tv.get_children():
                tv.delete(ch)
            for idx_r, r in enumerate(rows_data):
                tv.insert("", tk.END, iid=str(idx_r), values=(
                    r.get("word", ""),
                    "1=ON" if int(r.get("enabled", 1)) == 1 else "0=OFF",
                    r.get("memo", ""),
                ))

        def _on_sel(_e=None):
            sel = tv.selection()
            if not sel:
                return
            i = int(sel[0])
            item = rows_data[i]
            v_word.set(item.get("word", ""))
            v_en.set("1=ON" if int(item.get("enabled", 1)) == 1 else "0=OFF")
            v_memo.set(item.get("memo", ""))

        tv.bind("<<TreeviewSelect>>", _on_sel)
        _refresh_tv()

        ed_fr = tk.Frame(win, bg="#1e293b", padx=10, pady=8, highlightthickness=1, highlightbackground="#475569")
        ed_fr.pack(fill=tk.X, padx=14, pady=(0, 8))
        tk.Label(ed_fr, text="NG語句:", fg="#fecaca", bg="#1e293b", font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        tk.Entry(ed_fr, textvariable=v_word, width=28, bg="#0b1220", fg="#ffffff", insertbackground="#ffffff").pack(side=tk.LEFT, padx=(0, 8), ipady=2)
        tk.Label(ed_fr, text="有効:", fg="#e2e8f0", bg="#1e293b", font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Combobox(ed_fr, textvariable=v_en, values=["1=ON", "0=OFF"], state="readonly", width=8).pack(side=tk.LEFT, padx=(0, 8))
        tk.Label(ed_fr, text="メモ:", fg="#e2e8f0", bg="#1e293b", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT, padx=(0, 4))
        tk.Entry(ed_fr, textvariable=v_memo, width=22, bg="#0b1220", fg="#cbd5e1", insertbackground="#ffffff").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8), ipady=2)

        btn_bar = tk.Frame(win, bg="#0f172a", padx=14, pady=4)
        btn_bar.pack(fill=tk.X)

        def _add_ng():
            w = v_word.get().strip()
            if not w:
                return
            rows_data.append({
                "word": w,
                "enabled": 0 if v_en.get().startswith("0") else 1,
                "memo": v_memo.get().strip(),
            })
            v_word.set("")
            v_memo.set("")
            _refresh_tv()

        def _upd_ng():
            sel = tv.selection()
            w = v_word.get().strip()
            if not sel or not w:
                return
            i = int(sel[0])
            rows_data[i] = {
                "word": w,
                "enabled": 0 if v_en.get().startswith("0") else 1,
                "memo": v_memo.get().strip(),
            }
            _refresh_tv()

        def _del_ng():
            sel = tv.selection()
            if not sel:
                return
            i = int(sel[0])
            rows_data.pop(i)
            _refresh_tv()

        def _reset_defaults():
            existing = {r["word"].strip().lower() for r in rows_data}
            for d in theme_helper.DEFAULT_AI_NG_WORDS_ROWS:
                if d["word"].strip().lower() not in existing:
                    rows_data.append(dict(d))
            _refresh_tv()

        def _save_ng():
            try:
                theme_helper.save_ai_ng_words(ex_path, rows_data)
                self.append_log(f"🚫 [{os.path.basename(ex_path)}] のAI出力NG語句シート（{len(rows_data)}件）を保存しました。\n")
                messagebox.showinfo("保存完了", f"「{os.path.basename(ex_path)}」のAI出力NG語句を保存しました。", parent=win)
                win.destroy()
            except PermissionError:
                messagebox.showerror("保存エラー", f"「{os.path.basename(ex_path)}」をExcelで閉じてから保存してください。", parent=win)
            except Exception as exc:
                messagebox.showerror("保存エラー", str(exc), parent=win)

        tk.Button(btn_bar, text="＋ 追加", command=_add_ng, bg="#059669", fg="#ffffff", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btn_bar, text="✏️ 選択行を更新", command=_upd_ng, bg="#2563eb", fg="#ffffff", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btn_bar, text="🗑️ 削除", command=_del_ng, bg="#7f1d1d", fg="#fecaca", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btn_bar, text="📋 既定NG語句11件を補完", command=_reset_defaults, bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT)

        tk.Button(btn_bar, text="💾 保存して閉じる", command=_save_ng, bg="#10b981", fg="#052e16", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=16, pady=5, cursor="hand2").pack(side=tk.RIGHT, padx=(8, 0))
        tk.Button(btn_bar, text="キャンセル", command=win.destroy, bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=5, cursor="hand2").pack(side=tk.RIGHT)

    def toggle_ai_profile_panel(self):
        if self._ai_profile_expanded:
            self.ai_profile_panel.pack_forget()
            self._ai_profile_expanded = False
            self.btn_toggle_ai_profile.config(text="▼ 14項目を展開表示")
        else:
            self.ai_profile_panel.pack(fill=tk.X, pady=(4, 0))
            self._ai_profile_expanded = True
            self.btn_toggle_ai_profile.config(text="▲ 14項目を折りたたむ")

    def open_ai_profile_editor_modal(self):
        if not self._is_current_ai_sheet:
            return
        win = tk.Toplevel(self.root)
        win.title("AIプロンプト詳細設定（全14項目パステル表）")
        win.geometry("1040x680")
        win.configure(bg="#0f172a")
        win.transient(self.root)

        canvas_wrap = tk.Frame(win, bg="#0f172a")
        canvas_wrap.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)
        cv = tk.Canvas(canvas_wrap, bg="#ffffff", highlightthickness=1, highlightbackground="#cbd5e1")
        sb = ttk.Scrollbar(canvas_wrap, orient=tk.VERTICAL, command=cv.yview)
        inner = tk.Frame(cv, bg="#ffffff")
        inner.bind("<Configure>", lambda _e: cv.configure(scrollregion=cv.bbox("all")))
        win_id = cv.create_window((0, 0), window=inner, anchor="nw")
        cv.bind("<Configure>", lambda e: cv.itemconfigure(win_id, width=e.width))
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        win.bind("<MouseWheel>", lambda e: cv.yview_scroll(int(-1 * (e.delta / 120)), "units") if cv.winfo_exists() else None)

        inner.columnconfigure(0, minsize=230)
        inner.columnconfigure(1, weight=3)
        inner.columnconfigure(2, weight=2)

        for col_i, h_txt in enumerate(["項目名 (# 項目名で送信)", "設定値（ここを編集 ／ 空欄で省略）", "各項目の説明"]):
            tk.Label(
                inner,
                text=h_txt,
                bg="#4c1d95",
                fg="#ffffff",
                font=("Yu Gothic UI", 9, "bold"),
                anchor="w",
                padx=8,
                pady=6,
                relief=tk.SOLID,
                bd=1,
            ).grid(row=0, column=col_i, sticky="nsew")

        defs = theme_helper.AI_PROMPT_PROFILE_DEFS if HAS_THEME_HELPER else FALLBACK_AI_PROMPT_DEFS
        modal_texts: dict[str, tk.Text] = {}
        for idx, pdef in enumerate(defs, start=1):
            bg_c = f"#{pdef['color']}"
            tk.Label(
                inner,
                text=f"# {pdef['label']}",
                bg=bg_c,
                fg="#0f172a",
                font=("Yu Gothic UI", 9, "bold"),
                anchor="nw",
                padx=8,
                pady=8,
                relief=tk.SOLID,
                bd=1,
            ).grid(row=idx, column=0, sticky="nsew")

            ed = tk.Text(
                inner,
                height=3,
                font=("Yu Gothic UI", 9),
                bg="#ffffff",
                fg="#0f172a",
                insertbackground="#0f172a",
                wrap=tk.WORD,
                relief=tk.SOLID,
                bd=1,
                padx=6,
                pady=4,
            )
            ed.grid(row=idx, column=1, sticky="nsew")
            src_w = self.th_ai_profile_widgets.get(pdef["key"])
            cur_val = src_w.get("1.0", tk.END).rstrip("\n") if src_w is not None else pdef["default"]
            ed.insert("1.0", cur_val)
            modal_texts[pdef["key"]] = ed

            tk.Label(
                inner,
                text=pdef["desc"],
                bg="#f8fafc",
                fg="#475569",
                font=("Yu Gothic UI", 8),
                anchor="nw",
                justify="left",
                wraplength=290,
                padx=8,
                pady=8,
                relief=tk.SOLID,
                bd=1,
            ).grid(row=idx, column=2, sticky="nsew")

        tag_bar = tk.Frame(win, bg="#1e1b4b", padx=12, pady=6, highlightthickness=1, highlightbackground="#10b981")
        tag_bar.pack(fill=tk.X, padx=12, pady=(4, 0))
        tk.Label(
            tag_bar,
            text="🏷️ 出力ハッシュタグ（半角#で付与 / #〇〇,#○○ 等複数時は投稿ごとに順番）:",
            fg="#a7f3d0",
            bg="#1e1b4b",
            font=("Yu Gothic UI", 9, "bold"),
        ).pack(side=tk.LEFT, padx=(0, 8))
        modal_tag_var = tk.StringVar(value=self.th_ai_hashtags_var.get())
        tk.Entry(
            tag_bar,
            textvariable=modal_tag_var,
            font=("Yu Gothic UI", 9),
            bg="#0b1220",
            fg="#6ee7b7",
            insertbackground="#ffffff",
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground="#10b981",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=3)

        foot = tk.Frame(win, bg="#0f172a", pady=8, padx=12)
        foot.pack(fill=tk.X)

        def _apply_modal(save_now: bool = False, expand_themes: bool = False):
            for k, tw in modal_texts.items():
                dst = self.th_ai_profile_widgets.get(k)
                if dst is not None:
                    dst.delete("1.0", tk.END)
                    dst.insert("1.0", tw.get("1.0", tk.END).rstrip("\n"))
            self.th_ai_hashtags_var.set(modal_tag_var.get().strip())
            if expand_themes:
                win.destroy()
                self.one_click_expand_ai_themes_from_prompt()
                return
            if save_now:
                self.save_current_theme_settings()
            win.destroy()

        tk.Button(foot, text="キャンセル", command=win.destroy, bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=14, pady=5, cursor="hand2").pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(foot, text="💾 反映してExcelへ保存", command=lambda: _apply_modal(True, False), bg="#10b981", fg="#052e16", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=16, pady=5, cursor="hand2").pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(foot, text="⚡ 保存＋投稿テーマ(A〜H)を交互行へ1クリック展開", command=lambda: _apply_modal(True, True), bg="#0f766e", fg="#ffffff", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=5, cursor="hand2").pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(foot, text="✓ 画面に反映のみ", command=lambda: _apply_modal(False, False), bg="#2563eb", fg="#ffffff", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=5, cursor="hand2").pack(side=tk.RIGHT)

    def one_click_expand_ai_themes_from_prompt(self):
        if not self._is_current_ai_sheet:
            return
        if not HAS_THEME_HELPER or not hasattr(theme_helper, "parse_interleaved_themes_text"):
            messagebox.showerror("機能不足", "update_themes_excel.py が見つかりません。")
            return
        w_theme = self.th_ai_profile_widgets.get("ai_post_theme")
        w_cond = self.th_ai_profile_widgets.get("ai_post_conditions")
        w_main = self.th_ai_profile_widgets.get("ai_main_prompt")
        raw_theme = w_theme.get("1.0", tk.END).rstrip("\n") if w_theme is not None else ""
        raw_cond = w_cond.get("1.0", tk.END).rstrip("\n") if w_cond is not None else ""
        raw_main = w_main.get("1.0", tk.END).rstrip("\n") if w_main is not None else ""

        src_label = "# 投稿テーマ（切り口）"
        cats, items = theme_helper.parse_interleaved_themes_text(raw_theme)
        if len(items) < 2:
            cats_c, items_c = theme_helper.parse_interleaved_themes_text(raw_cond)
            if len(items_c) >= 2:
                cats, items = cats_c, items_c
                src_label = "# 今回のポスト条件・依頼内容"
        if len(items) < 2:
            cats_m, items_m = theme_helper.parse_interleaved_themes_text(raw_main)
            if len(items_m) >= 2:
                cats, items = cats_m, items_m
                src_label = "# ポスト作成指示"

        if len(items) < 2:
            # まだ「投稿テーマ（切り口）」にも「今回のポスト条件」「ポスト作成指示」にも複数テーマ一覧が入っていない場合はモーダルを開く
            self.open_ai_theme_expander_modal()
            return

        self.th_mode_var.set("0: 上から順")
        if raw_main:
            cleaned, changed = theme_helper.replace_theme_section_in_prompt(raw_main)
            if changed and w_main is not None:
                w_main.delete("1.0", tk.END)
                w_main.insert("1.0", cleaned)

        new_rows = [
            {
                "no": i + 1,
                "text": p_text,
                "post_time": "",
                "image": "",
                "status": "有効",
                "posted_at": "",
            }
            for i, p_text in enumerate(items)
        ]
        settings = self._collect_theme_settings_from_ui()
        if self._save_theme_sheet_back(settings, new_rows):
            ex_path = self._get_current_theme_excel_path() or ""
            sname = self.theme_sheet_var.get().strip()
            src_summary = f"{len(cats)}カテゴリ → 交互順 {len(items)}行" if cats else f"全{len(items)}行"
            self.append_log(
                f"⚡ [{os.path.basename(ex_path)} / {sname}] {src_label} の {src_summary}へ展開し「0: 上から順」で保存しました。\n"
            )
            messagebox.showinfo(
                "1クリック展開完了",
                f"{src_label} 内の {src_summary} に展開し、\n"
                f"投稿モードを「0: 上から順」に設定してExcelへ保存しました！\n\n"
                f"（AI実行時はその順番で選ばれた1件のテーマのみを # 投稿テーマ（切り口） / # 今回のポスト条件・依頼内容 として送信し、最終行の次は1行目へ戻ります）",
            )

    def save_current_theme_settings(self):
        ex_path = self._get_current_theme_excel_path()
        sname = self.theme_sheet_var.get().strip()
        if not ex_path or not sname:
            messagebox.showwarning("選択確認", "アカウントExcelとシートを選択してください。")
            return
        if self._save_theme_sheet_back(self._collect_theme_settings_from_ui(), list(self._theme_tweets_cache)):
            kind = "AIポスト設定" if self._is_current_ai_sheet else "テーマ設定"
            self.append_log(f"💾 [{os.path.basename(ex_path)} / {sname}] の{kind}を保存しました。\n")
            messagebox.showinfo("保存完了", f"「{os.path.basename(ex_path)}」のシート「{sname}」({kind}) を保存しました。")

    def open_ai_theme_expander_modal(self):
        if not self._is_current_ai_sheet:
            return
        if not HAS_THEME_HELPER or not hasattr(theme_helper, "parse_interleaved_themes_text"):
            messagebox.showerror("機能不足", "update_themes_excel.py が見つかりません。")
            return

        win = tk.Toplevel(self.root)
        win.title("テーマ一覧(A〜H)を交互ループ行(40件等)へ自動展開")
        win.geometry("920x640")
        win.configure(bg="#0f172a")
        win.transient(self.root)

        tk.Label(
            win,
            text="🔀 「### A. テーマ名」＋「- 箇条書き」形式を貼り付けると、A1→B1→…→H1→A2→… の交互順に自動分解し、H5の次はA1へ戻るループを作成します。",
            fg="#e2e8f0",
            bg="#0f172a",
            font=("Yu Gothic UI", 9, "bold"),
            wraplength=880,
            justify="left",
        ).pack(anchor="w", padx=14, pady=(12, 6))

        src_txt = tk.Text(
            win,
            height=13,
            font=("Yu Gothic UI", 9),
            bg="#0b1220",
            fg="#f8fafc",
            insertbackground="#ffffff",
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground="#475569",
            wrap=tk.WORD,
        )
        src_txt.pack(fill=tk.BOTH, expand=True, padx=14, pady=(0, 8))

        cur_theme_box = ""
        w_theme = self.th_ai_profile_widgets.get("ai_post_theme")
        if w_theme is not None:
            cur_theme_box = w_theme.get("1.0", tk.END).rstrip("\n")
        cur_main_prompt = ""
        w_main = self.th_ai_profile_widgets.get("ai_main_prompt")
        if w_main is not None:
            cur_main_prompt = w_main.get("1.0", tk.END).rstrip("\n")
        if cur_theme_box and ("\n" in cur_theme_box or "###" in cur_theme_box or "発信テーマ" in cur_theme_box or "A." in cur_theme_box):
            src_txt.insert("1.0", cur_theme_box)
        elif cur_main_prompt and ("###" in cur_main_prompt or "発信テーマ" in cur_main_prompt):
            src_txt.insert("1.0", cur_main_prompt)

        opt_frame = tk.Frame(win, bg="#0f172a")
        opt_frame.pack(fill=tk.X, padx=14, pady=(0, 6))
        var_set_seq = tk.BooleanVar(value=True)
        var_clean_main = tk.BooleanVar(value=True)
        var_replace_rows = tk.BooleanVar(value=True)
        tk.Checkbutton(
            opt_frame,
            text="投稿モードを「0: 上から順」へ自動切替（40件ループ用）",
            variable=var_set_seq,
            fg="#cbd5e1",
            bg="#0f172a",
            selectcolor="#1e293b",
            activebackground="#0f172a",
            activeforeground="#ffffff",
            font=("Yu Gothic UI", 8),
        ).pack(anchor="w")
        tk.Checkbutton(
            opt_frame,
            text="上段の「ポスト作成指示」内の「5. 発信テーマ」一覧部分を「指定された1テーマのみ使う」指示へ自動整理",
            variable=var_clean_main,
            fg="#cbd5e1",
            bg="#0f172a",
            selectcolor="#1e293b",
            activebackground="#0f172a",
            activeforeground="#ffffff",
            font=("Yu Gothic UI", 8),
        ).pack(anchor="w")
        tk.Checkbutton(
            opt_frame,
            text="現在の下段リストを置き換える（チェックOFFで末尾に追加）",
            variable=var_replace_rows,
            fg="#cbd5e1",
            bg="#0f172a",
            selectcolor="#1e293b",
            activebackground="#0f172a",
            activeforeground="#ffffff",
            font=("Yu Gothic UI", 8),
        ).pack(anchor="w")

        preview_lbl = tk.Label(
            win,
            text="プレビュー結果がここに表示されます",
            fg="#93c5fd",
            bg="#1e293b",
            font=("Yu Gothic UI", 8),
            justify="left",
            anchor="w",
            padx=10,
            pady=6,
        )
        preview_lbl.pack(fill=tk.X, padx=14, pady=(0, 8))

        def _refresh_preview():
            raw = src_txt.get("1.0", tk.END)
            if hasattr(theme_helper, "parse_interleaved_themes_with_slots"):
                cats, entries = theme_helper.parse_interleaved_themes_with_slots(raw)
                items = [e["text"] for e in entries]
                if not items:
                    preview_lbl.config(text="⚠️ 展開できるテーマ項目が見つかりませんでした。", fg="#fca5a5")
                    return cats, items
                sample_head = " / ".join(
                    f"[{e['slot']}]{e['topic'] or e['category']}"[:30]
                    for e in entries[:3]
                )
            else:
                cats, items = theme_helper.parse_interleaved_themes_text(raw)
                if not items:
                    preview_lbl.config(text="⚠️ 展開できるテーマ項目が見つかりませんでした。", fg="#fca5a5")
                    return cats, items
                sample_head = " / ".join(it.replace("\n", " ")[:32] for it in items[:3])
            preview_lbl.config(
                text=f"✅ {len(cats)}カテゴリ → 計 {len(items)}行 を生成予定（例: {sample_head}...）",
                fg="#86efac",
            )
            return cats, items

        _refresh_preview()

        def _apply_expanded():
            cats, items = _refresh_preview()
            if not items:
                return
            if var_set_seq.get():
                self.th_mode_var.set("0: 上から順")
            if var_clean_main.get() and w_main is not None:
                cleaned, changed = theme_helper.replace_theme_section_in_prompt(w_main.get("1.0", tk.END))
                if changed:
                    w_main.delete("1.0", tk.END)
                    w_main.insert("1.0", cleaned)

            base_list = [] if var_replace_rows.get() else list(self._theme_tweets_cache)
            start_no = len(base_list) + 1
            for i, p_text in enumerate(items):
                base_list.append({
                    "no": start_no + i,
                    "text": p_text,
                    "post_time": "",
                    "image": "",
                    "status": "有効",
                    "posted_at": "",
                })
            settings = self._collect_theme_settings_from_ui()
            if self._save_theme_sheet_back(settings, base_list):
                win.destroy()
                messagebox.showinfo(
                    "展開完了",
                    f"{len(cats)}カテゴリから交互順で {len(items)} 行を登録し、保存しました。\n"
                    "「0: 上から順」により最終行の次は自動で1行目へ戻ってループします。",
                )

        btn_bar = tk.Frame(win, bg="#0f172a")
        btn_bar.pack(fill=tk.X, padx=14, pady=(0, 12))
        tk.Button(
            btn_bar,
            text="閉じる",
            command=win.destroy,
            bg="#334155",
            fg="#ffffff",
            font=("Yu Gothic UI", 9),
            relief=tk.FLAT,
            padx=12,
            pady=5,
            cursor="hand2",
        ).pack(side=tk.RIGHT, padx=(8, 0))
        tk.Button(
            btn_bar,
            text="🚀 この内容で交互行を展開して保存",
            command=_apply_expanded,
            bg="#0f766e",
            fg="#ffffff",
            font=("Yu Gothic UI", 9, "bold"),
            relief=tk.FLAT,
            padx=14,
            pady=5,
            cursor="hand2",
        ).pack(side=tk.RIGHT, padx=(8, 0))
        tk.Button(
            btn_bar,
            text="🔍 件数・順序をプレビュー",
            command=_refresh_preview,
            bg="#2563eb",
            fg="#ffffff",
            font=("Yu Gothic UI", 9),
            relief=tk.FLAT,
            padx=12,
            pady=5,
            cursor="hand2",
        ).pack(side=tk.RIGHT)

    def reset_theme_status(self, all_sheets: bool = False):
        ex_path = self._get_current_theme_excel_path()
        sname = self.theme_sheet_var.get().strip()
        if not ex_path or not HAS_OPENPYXL:
            return
        if not all_sheets and not sname:
            return
        if (not all_sheets) and self._is_current_ai_sheet:
            if not messagebox.askyesno(
                "生成日時リセット確認",
                f"「{os.path.basename(ex_path)} / {sname}」の全行の最終生成日時をクリアし、1行目から順番を再スタートしますか？",
            ):
                return
            try:
                wb = openpyxl.load_workbook(ex_path)
                if sname in wb.sheetnames and HAS_THEME_HELPER:
                    ws = wb[sname]
                    ai_st, prompts = theme_helper._read_ai_sheet_data(ws)
                    for p_it in prompts:
                        p_it["posted_at"] = ""
                    theme_helper._apply_ai_sheet_design(ws, ai_st, prompts)
                wb.save(ex_path)
                self.on_theme_sheet_changed()
                self.refresh_dashboard()
                messagebox.showinfo("リセット完了", f"「{sname}」の最終生成日時をリセットしました。次回は1行目から再開します。")
            except PermissionError:
                messagebox.showerror("エラー", f"「{os.path.basename(ex_path)}」をExcelで閉じているか確認してください。")
            except Exception as e:
                messagebox.showerror("エラー", str(e))
            return
        scope_label = f"「{os.path.basename(ex_path)}」の全固定テーマ" if all_sheets else f"「{os.path.basename(ex_path)} / {sname}」"
        if not messagebox.askyesno("ステータス一括リセット確認", f"{scope_label} のステータスをすべて未投稿(pending)にリセットしますか？\n（※AIポストシートは対象外として保持されます）"):
            return
        try:
            wb = openpyxl.load_workbook(ex_path)
            targets = [s for s in wb.sheetnames if s not in LEGACY_IGNORED_SHEETS] if all_sheets else [sname]
            for ts in targets:
                if ts not in wb.sheetnames:
                    continue
                ws = wb[ts]
                if HAS_THEME_HELPER and theme_helper._is_ai_sheet(ws, ts):
                    continue
                if HAS_THEME_HELPER:
                    st, tws = theme_helper._read_existing_sheet_data(ws, {"time_range": "0:00-0:00", "weekdays": "毎日", "interval": "120~360分", "mode": "1: ランダム", "active": "有効"})
                    for item in tws:
                        item["status"] = "pending"
                        item["posted_at"] = ""
                    theme_helper._apply_theme_sheet_design(ws, st, tws)
            wb.save(ex_path)
            self.on_theme_sheet_changed()
            self.refresh_dashboard()
            messagebox.showinfo("リセット完了", f"{scope_label} をすべて未投稿にリセットしました。")
        except PermissionError:
            messagebox.showerror("エラー", f"「{os.path.basename(ex_path)}」をExcelで閉じているか確認してください。")
        except Exception as e:
            messagebox.showerror("エラー", str(e))

    def create_new_account_excel(self, prefill_name: str = ""):
        if not HAS_OPENPYXL:
            return
        raw = prefill_name or simpledialog.askstring(
            "新規アカウントExcel作成",
            "作成するアカウントIDまたはファイル名（例: my_account → my_account.xlsx）:",
            parent=self.root,
        )
        if not raw:
            return
        clean = sanitize_profile_name(raw)
        if not clean:
            return
        fname = clean if clean.lower().endswith(".xlsx") else f"{clean}.xlsx"
        target_path = os.path.join(self.app_dir, fname)
        if os.path.exists(target_path):
            messagebox.showinfo("既存ファイル", f"「{fname}」はすでに存在します。")
            self.refresh_theme_account_list()
            self.theme_acc_var.set(fname)
            self.on_theme_account_changed()
            return
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "テーマ1"
            default_st = {
                "time_range": "0:00-0:00",
                "weekdays": "毎日",
                "interval": "120~360分",
                "mode": "1: ランダム",
                "active": "有効",
                "memo": theme_helper.DEFAULT_MEMO if HAS_THEME_HELPER else "",
            }
            sample_tweets = [
                {"no": 1, "text": "サンプル投稿です（GUIやExcelから書き換えてください）", "post_time": "", "image": "", "status": "pending", "posted_at": ""},
            ]
            if HAS_THEME_HELPER:
                theme_helper._apply_theme_sheet_design(ws, default_st, sample_tweets)
                ws_ai = wb.create_sheet(title="AIポスト")
                default_ai_st = {
                    "time_range": "0:00-0:00",
                    "weekdays": "毎日",
                    "interval": "120~360分",
                    "active": "無効",
                    "memo": theme_helper.DEFAULT_AI_MEMO,
                    "ai_engine": "duckai",
                    "ai_model": "",
                    "ai_fallback": "",
                    "ai_window_link": "1",
                    "ai_api_or_url": "",
                }
                sample_prompts = [
                    {"no": 1, "text": "読者の共感を呼ぶ自然なXポストを1件作成してください。", "post_time": "", "image": "", "status": "有効", "posted_at": ""},
                ]
                theme_helper._apply_ai_sheet_design(ws_ai, default_ai_st, sample_prompts)
                ws_del = wb.create_sheet(title=theme_helper.AUTO_DELETE_SHEET_NAME)
                theme_helper._apply_auto_delete_sheet_design(ws_del, theme_helper.DEFAULT_AUTO_DELETE_ROWS)
                if hasattr(theme_helper, "ACCOUNT_SETTINGS_SHEET_NAME"):
                    ws_acc = wb.create_sheet(title=theme_helper.ACCOUNT_SETTINGS_SHEET_NAME)
                    theme_helper._apply_account_settings_sheet_design(ws_acc, dict(theme_helper.DEFAULT_ACCOUNT_SETTINGS))
                if hasattr(theme_helper, "AI_NG_WORDS_SHEET_NAME"):
                    ws_ng = wb.create_sheet(title=theme_helper.AI_NG_WORDS_SHEET_NAME)
                    theme_helper._apply_ai_ng_words_sheet_design(ws_ng, [dict(x) for x in theme_helper.DEFAULT_AI_NG_WORDS_ROWS])
            wb.save(target_path)
            self.refresh_excel_files()
            self.refresh_theme_account_list()
            self.theme_acc_var.set(fname)
            self.on_theme_account_changed()
            self.refresh_dashboard()
            self.refresh_accounts()
            messagebox.showinfo("作成完了", f"テンプレート（テーマ1 + AIポスト + 自動削除設定 + アカウント設定 + AI出力NG語句）から「{fname}」を作成しました！")
        except Exception as e:
            messagebox.showerror("作成エラー", str(e))

    def add_ai_post_sheet(self, target_excel_path: str | None = None):
        ex_path = target_excel_path or self._get_current_theme_excel_path()
        if not ex_path or not HAS_OPENPYXL:
            messagebox.showwarning("選択確認", "先にアカウントExcelを選択（または作成）してください。")
            return
        try:
            wb = openpyxl.load_workbook(ex_path)
            base_name = "AIポスト"
            default_name = base_name
            idx = 2
            while default_name in wb.sheetnames:
                default_name = f"{base_name}{idx}"
                idx += 1
            new_name = simpledialog.askstring(
                "AIポストシート作成",
                f"「{os.path.basename(ex_path)}」に追加するAIポストシート名（通常ポストとは完全分離されます）:",
                initialvalue=default_name,
                parent=self.root,
            )
            if not new_name:
                return
            new_name = re.sub(r'[\\/*?:\[\]]', "_", new_name.strip())[:31]
            if not new_name:
                return
            if not (new_name.lower().startswith("aiポスト") or new_name.lower() == "ai"):
                # シート名だけでも確実に判別できるよう推奨しつつ、A3にAIエンジンヘッダーが入るため任意名でもOK
                pass
            if new_name in wb.sheetnames:
                messagebox.showerror("重複", f"シート「{new_name}」はすでに存在します。")
                return
            ws = wb.create_sheet(title=new_name)
            acc_label = os.path.splitext(os.path.basename(ex_path))[0].lstrip("@")
            default_ai_st = {
                "time_range": "0:00-0:00",
                "weekdays": "毎日",
                "interval": "120~360分",
                "active": "有効",
                "memo": theme_helper.DEFAULT_AI_MEMO if HAS_THEME_HELPER else "",
                "ai_engine": "duckai",
                "ai_model": "",
                "ai_fallback": "",
                "ai_window_link": "1",
                "ai_api_or_url": "",
            }
            sample_prompts = [
                {
                    "no": 1,
                    "text": f"@{acc_label} として、フォロワーの共感を呼ぶ有益なXポストを1件作成してください。",
                    "post_time": "",
                    "image": "",
                    "status": "有効",
                    "posted_at": "",
                }
            ]
            if HAS_THEME_HELPER:
                theme_helper._apply_ai_sheet_design(ws, default_ai_st, sample_prompts)
            wb.save(ex_path)
            self.refresh_theme_account_list()
            self.theme_acc_var.set(os.path.basename(ex_path))
            self.on_theme_account_changed()
            self.theme_sheet_var.set(new_name)
            self.on_theme_sheet_changed()
            self.refresh_dashboard()
            self.notebook.select(self.tab_themes)
            self.append_log(f"🤖 [{os.path.basename(ex_path)}] に固定ポストと完全分離された「{new_name}」シートを作成しました。\n")
        except PermissionError:
            messagebox.showerror("エラー", "Excelを閉じてから実行してください。")
        except Exception as e:
            messagebox.showerror("エラー", str(e))

    def create_ai_post_for_selected_account(self):
        uid = self.acc_id_var.get().strip()
        if not uid:
            messagebox.showwarning("アカウント選択", "アカウント一覧から対象アカウントを選択（またはIDを入力）してください。")
            return
        clean = sanitize_profile_name(uid)
        ex_path = self._find_account_excel_path(clean)
        if not ex_path:
            if not messagebox.askyesno("Excel未作成", f"「{clean}.xlsx」がまだ存在しません。\n先に作成してからAIポストシートを追加しますか？"):
                return
            self.create_new_account_excel(prefill_name=clean)
            ex_path = self._find_account_excel_path(clean)
        if ex_path:
            self.add_ai_post_sheet(target_excel_path=ex_path)

    def launch_ai_fixed_window(self):
        if not HAS_AI_ENGINE:
            messagebox.showerror("モジュール不足", "ai_post_engine.py が見つかりません。")
            return
        if not find_chrome_executable():
            messagebox.showerror("エラー", "Google Chrome が見つかりませんでした。")
            return
        self.append_log("🤖 AI専用固定ウィンドウを確認・起動しています...\n")

        def _worker():
            try:
                ok = ai_post_engine.ensure_fixed_ai_chrome_window(app_dir=self.app_dir)
                self.root.after(0, lambda: self._on_ai_window_launched(ok, None))
            except Exception as exc:
                self.root.after(0, lambda err_msg=str(exc): self._on_ai_window_launched(False, err_msg))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_ai_window_launched(self, ok: bool, err_msg: str | None):
        if err_msg:
            messagebox.showerror("AI窓起動エラー", err_msg)
            return
        self._last_ai_alive = bool(ok)
        self.refresh_profiles()
        if ok:
            self.append_log(
                f"🤖 AI専用固定ウィンドウ ({ai_post_engine.AI_WINDOW_PROFILE_NAME}, CDP:{ai_post_engine.AI_WINDOW_CDP_PORT}) を開きました。\n"
                "※ 各Xアカウントのブラウザウィンドウとは完全分離されています。ここでChatGPT/Gemini/Claude等にログインしたままにできます。\n"
            )
            messagebox.showinfo(
                "AI専用固定窓 起動",
                f"AI専用の固定Chromeウィンドウを開きました。\n\n"
                f"・保存先: browser_sessions/{ai_post_engine.AI_WINDOW_PROFILE_NAME}\n"
                f"・Xアカウント用のChromeウィンドウとは完全に別管理のため、\n"
                f"  ボット巡回や停止を行ってもAI専用窓は閉じません。\n"
                f"・ChatGPT / Gemini / Claude / Grok などに一度ログインしておくとそのまま自動連携できます。",
            )
        else:
            messagebox.showwarning("AI窓起動", "AI専用固定ウィンドウの起動確認がタイムアウトしました。少し待ってから再度お試しください。")

    def test_generate_ai_post_preview(self):
        if not self._is_current_ai_sheet:
            return
        if not HAS_AI_ENGINE:
            messagebox.showerror("エラー", "ai_post_engine.py が読み込めません。")
            return
        settings = self._collect_theme_settings_from_ui()
        ex_path_preview = self._get_current_theme_excel_path()
        if ex_path_preview and HAS_THEME_HELPER and hasattr(theme_helper, "load_account_settings"):
            acc_cfg_p = theme_helper.load_account_settings(ex_path_preview)
            settings["ai_same_retry_enabled"] = str(acc_cfg_p.get("ai_same_retry_enabled", 1))
            settings["ai_same_retry_count"] = str(acc_cfg_p.get("ai_same_retry_count", 3))
            settings["ai_skip_db_enabled"] = str(acc_cfg_p.get("ai_skip_db_enabled", 0))
            settings["ai_ng_check_enabled"] = str(acc_cfg_p.get("ai_ng_check_enabled", 1))
            if int(acc_cfg_p.get("ai_ng_check_enabled", 1)) == 1 and hasattr(theme_helper, "load_ai_ng_words"):
                ng_rows_p = theme_helper.load_ai_ng_words(ex_path_preview)
                settings["ai_ng_words"] = ",".join(r["word"] for r in ng_rows_p if int(r.get("enabled", 1)) == 1 and r.get("word"))
            else:
                settings["ai_ng_words"] = ""
        prompt_txt = self.post_text_widget.get("1.0", tk.END).strip()

        def _fmt_row_summary(item: dict, idx: int, total: int) -> str:
            raw = str(item.get("text") or "").strip()
            m_t = re.search(r"【今回の発信テーマ】\s*(.+)", raw)
            m_k = re.search(r"【今回の切り口・トピック】\s*(.+)", raw)
            if m_t and m_k:
                s = f"{m_k.group(1).strip()}（{m_t.group(1).strip()}）"
            elif m_k:
                s = m_k.group(1).strip()
            else:
                s = " ／ ".join(ln.strip() for ln in raw.splitlines() if ln.strip())[:60]
            return f"[{idx + 1}/{total} No.{item.get('no') or (idx + 1)}] {s}"

        def _parse_dt(val: str):
            v = str(val or "").strip()
            if not v:
                return None
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
                try:
                    return datetime.strptime(v, fmt)
                except Exception:
                    pass
            return None

        active_rows = [
            (i, r) for i, r in enumerate(self._theme_tweets_cache)
            if str(r.get("status") or "有効").strip() not in ("無効", "停止", "OFF", "off", "0", "false")
            and str(r.get("text") or "").strip()
        ]

        cur_label = ""
        nxt_label = ""
        is_seq = str(settings.get("mode") or "").startswith("0")
        prompt_is_default = ai_post_engine.is_default_row_prompt(prompt_txt)
        has_explicit_or_multi_rows = any(
            ai_post_engine.is_explicit_theme_row(r[1].get("text", ""))
            for r in active_rows
        ) or len([r for r in active_rows if not ai_post_engine.is_default_row_prompt(r[1].get("text", ""))]) >= 2

        if (not prompt_txt or (prompt_is_default and has_explicit_or_multi_rows)) and active_rows:
            if is_seq:
                cur_pair = min(
                    active_rows,
                    key=lambda pair: (0 if _parse_dt(pair[1].get("posted_at", "")) is None else 1, _parse_dt(pair[1].get("posted_at", "")) or datetime.min, pair[0]),
                )
                if len(active_rows) > 1:
                    nxt_pair = min(
                        active_rows,
                        key=lambda pair: (1, datetime.max, pair[0]) if pair[0] == cur_pair[0] else (0 if _parse_dt(pair[1].get("posted_at", "")) is None else 1, _parse_dt(pair[1].get("posted_at", "")) or datetime.min, pair[0]),
                    )
                    nxt_label = _fmt_row_summary(nxt_pair[1], nxt_pair[0], len(self._theme_tweets_cache))
                else:
                    nxt_label = _fmt_row_summary(cur_pair[1], cur_pair[0], len(self._theme_tweets_cache)) + " (1件ループ)"
            else:
                cur_pair = active_rows[0]
                nxt_label = f"ランダム選択（候補 {len(active_rows)} 件から抽選）"
            prompt_txt = str(cur_pair[1].get("text") or "").strip()
            cur_label = _fmt_row_summary(cur_pair[1], cur_pair[0], len(self._theme_tweets_cache))
        elif prompt_txt and not prompt_is_default:
            m_t = re.search(r"【今回の発信テーマ】\s*(.+)", prompt_txt)
            m_k = re.search(r"【今回の切り口・トピック】\s*(.+)", prompt_txt)
            if m_t and m_k:
                cur_label = f"{m_k.group(1).strip()}（{m_t.group(1).strip()}）"
            elif m_k:
                cur_label = m_k.group(1).strip()
            else:
                cur_label = " ／ ".join(ln.strip() for ln in prompt_txt.splitlines() if ln.strip())[:60]

        if not prompt_txt and not str(settings.get("ai_main_prompt") or "").strip():
            prompt_txt = settings.get("memo") or ""

        ex_path = self._get_current_theme_excel_path() or ""
        acc_label = os.path.splitext(os.path.basename(ex_path))[0].lstrip("@") or "preview"
        sname = self.theme_sheet_var.get().strip() or "AIポスト"

        selected_box_theme = ""
        box_theme_src = ""
        preview_theme_key = f"preview::{acc_label.lower()}::{sname}"
        if not ai_post_engine.is_explicit_theme_row(prompt_txt):
            _tb = str(settings.get("ai_post_theme") or "").strip()
            _cb = str(settings.get("ai_post_conditions") or "").strip()
            if ai_post_engine.extract_theme_candidates(_tb):
                box_theme_src = _tb
            elif ai_post_engine.extract_theme_candidates(_cb):
                box_theme_src = _cb
            if box_theme_src:
                selected_box_theme, box_idx, box_total, nxt_box_theme = ai_post_engine.get_next_ai_theme_from_box(
                    box_theme_src,
                    state_key=preview_theme_key,
                    app_dir=self.app_dir,
                    advance=False,
                )
                nxt_idx = (box_idx % box_total) + 1
                cur_slot = ai_post_engine.get_theme_slot_label(box_theme_src, box_idx - 1)
                nxt_slot = ai_post_engine.get_theme_slot_label(box_theme_src, nxt_idx - 1)
                cur_slot_s = f" {cur_slot}" if cur_slot else ""
                nxt_slot_s = f" {nxt_slot}" if nxt_slot else ""
                cur_label = f"[{box_idx}/{box_total}{cur_slot_s}] {ai_post_engine.format_theme_item_summary(selected_box_theme)}"
                nxt_label = f"[{nxt_idx}/{box_total}{nxt_slot_s}] {ai_post_engine.format_theme_item_summary(nxt_box_theme)}"

        if cur_label:
            self.append_log(f"🎯 [{acc_label}] 今のテーマ -> {cur_label}\n")
        if nxt_label:
            self.append_log(f"⏭️ [{acc_label}] 次のテーマ -> {nxt_label}\n")

        raw_hashtags = settings.get("ai_hashtags", "")
        preview_tag_key = f"preview::{acc_label.lower()}::{sname}"
        selected_hashtag, tag_idx, tag_total, nxt_tag = ai_post_engine.get_next_ai_hashtag(
            raw_hashtags,
            state_key=preview_tag_key,
            app_dir=self.app_dir,
            advance=False,
        )
        if selected_hashtag:
            self.append_log(
                f"🏷️ [{acc_label}] 今回のハッシュタグ -> {selected_hashtag} ({tag_idx}/{tag_total}件目 / 次回: {nxt_tag})\n"
            )

        self.append_log(f"✨ AIテスト生成を実行中 (エンジン={settings['ai_engine']} / モデル={settings['ai_model'] or '既定'})...\n")

        def _worker():
            try:
                generated, used_eng = ai_post_engine.generate_ai_post(
                    prompt_instruction=prompt_txt,
                    ai_settings=settings,
                    account_name=acc_label,
                    clean_id=acc_label.lower(),
                    app_dir=self.app_dir,
                    selected_hashtag=selected_hashtag,
                    sheet_name=sname,
                    selected_theme_item=selected_box_theme or None,
                )
                if selected_hashtag:
                    ai_post_engine.advance_ai_hashtag(
                        raw_hashtags,
                        state_key=preview_tag_key,
                        app_dir=self.app_dir,
                    )
                if selected_box_theme and box_theme_src:
                    ai_post_engine.advance_ai_theme_from_box(
                        box_theme_src,
                        state_key=preview_theme_key,
                        app_dir=self.app_dir,
                    )
                self.root.after(0, lambda: self._on_ai_preview_done(generated, used_eng, None))
            except Exception as exc:
                self.root.after(0, lambda: self._on_ai_preview_done("", "", str(exc)))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_ai_preview_done(self, text: str, used_eng: str, err: str | None):
        if err:
            self.append_log(f"⚠️ AIテスト生成エラー: {err}\n")
            messagebox.showerror("AIテスト生成エラー", err)
            return
        self.append_log(f"✨ AIテスト生成結果 ({used_eng}):\n{text}\n")
        messagebox.showinfo(f"AIテスト生成成功 ({used_eng})", f"生成されたポスト内容（{len(text)}文字）:\n\n{text}")

    def add_theme_sheet(self):
        ex_path = self._get_current_theme_excel_path()
        if not ex_path or not HAS_OPENPYXL:
            messagebox.showwarning("選択確認", "先にアカウントExcelを選択してください。")
            return
        new_name = simpledialog.askstring("新規テーマシート追加", "新しいテーマ（シート）名（例: 朝挨拶 / 商品紹介）:", parent=self.root)
        if not new_name:
            return
        new_name = re.sub(r'[\\/*?:\[\]]', "_", new_name.strip())[:31]
        if not new_name:
            return
        try:
            wb = openpyxl.load_workbook(ex_path)
            if new_name in wb.sheetnames:
                messagebox.showerror("重複", f"シート「{new_name}」はすでに存在します。")
                return
            ws = wb.create_sheet(title=new_name)
            default_st = {
                "time_range": "0:00-0:00",
                "weekdays": "毎日",
                "interval": "120~360分",
                "mode": "1: ランダム",
                "active": "有効",
                "memo": theme_helper.DEFAULT_MEMO if HAS_THEME_HELPER else "",
            }
            if HAS_THEME_HELPER:
                theme_helper._apply_theme_sheet_design(ws, default_st, [])
            wb.save(ex_path)
            self.on_theme_account_changed()
            self.theme_sheet_var.set(new_name)
            self.on_theme_sheet_changed()
            self.refresh_dashboard()
        except PermissionError:
            messagebox.showerror("エラー", "Excelを閉じてから実行してください。")
        except Exception as e:
            messagebox.showerror("エラー", str(e))

    def duplicate_theme_sheet(self):
        ex_path = self._get_current_theme_excel_path()
        sname = self.theme_sheet_var.get().strip()
        if not ex_path or not sname or not HAS_OPENPYXL:
            return
        new_name = simpledialog.askstring("テーマ複製", f"「{sname}」の複製先シート名:", initialvalue=f"{sname}_コピー"[:31], parent=self.root)
        if not new_name:
            return
        new_name = re.sub(r'[\\/*?:\[\]]', "_", new_name.strip())[:31]
        try:
            wb = openpyxl.load_workbook(ex_path)
            if new_name in wb.sheetnames:
                messagebox.showerror("重複", f"「{new_name}」はすでに存在します。")
                return
            copied = wb.copy_worksheet(wb[sname])
            copied.title = new_name
            wb.save(ex_path)
            self.on_theme_account_changed()
            self.theme_sheet_var.set(new_name)
            self.on_theme_sheet_changed()
            self.refresh_dashboard()
        except PermissionError:
            messagebox.showerror("エラー", "Excelを閉じてから実行してください。")
        except Exception as e:
            messagebox.showerror("エラー", str(e))

    def delete_theme_sheet(self):
        ex_path = self._get_current_theme_excel_path()
        sname = self.theme_sheet_var.get().strip()
        if not ex_path or not sname or not HAS_OPENPYXL:
            return
        try:
            wb = openpyxl.load_workbook(ex_path)
            if len(wb.sheetnames) <= 1:
                messagebox.showwarning("削除不可", "最後の1シートは削除できません。")
                return
            if not messagebox.askyesno("削除確認", f"「{os.path.basename(ex_path)}」からテーマ「{sname}」を削除しますか？"):
                return
            wb.remove(wb[sname])
            wb.save(ex_path)
            self.on_theme_account_changed()
            self.refresh_dashboard()
        except PermissionError:
            messagebox.showerror("エラー", "Excelを閉じてから実行してください。")
        except Exception as e:
            messagebox.showerror("エラー", str(e))

    def open_current_theme_excel(self):
        ex_path = self._get_current_theme_excel_path()
        if ex_path:
            self.open_path(ex_path)

    def _browse_post_image(self, folder: bool = False):
        if folder:
            chosen = filedialog.askdirectory(initialdir=self.images_root, title="画像フォルダを選択")
        else:
            chosen = filedialog.askopenfilename(
                initialdir=self.images_root,
                title="添付画像を選択",
                filetypes=[("Image files", "*.png *.jpg *.jpeg *.webp *.gif"), ("All files", "*.*")],
            )
        if not chosen:
            return
        try:
            rel = os.path.relpath(chosen, self.app_dir).replace("\\", "/")
            if not rel.startswith(".."):
                if rel.startswith("images/"):
                    sub = rel[len("images/"):]
                    chosen_str = sub if folder else rel
                else:
                    chosen_str = rel
            else:
                chosen_str = chosen
        except Exception:
            chosen_str = chosen
        self.post_img_var.set(chosen_str)

    def on_select_post_row(self, _event=None):
        sel = self.post_tree.selection()
        if not sel:
            return
        try:
            idx = int(sel[0])
        except Exception:
            return
        if not (0 <= idx < len(self._theme_tweets_cache)):
            return
        self._selected_post_index = idx
        t = self._theme_tweets_cache[idx]
        self.post_text_widget.delete("1.0", tk.END)
        self.post_text_widget.insert("1.0", t.get("text", ""))
        self.post_ptime_var.set(t.get("post_time", ""))
        self.post_img_var.set(t.get("image", ""))
        self.post_del_var.set(t.get("delete_time", ""))
        if self._is_current_ai_sheet:
            st_val = t.get("status") or "有効"
            self.post_status_var.set("無効" if st_val in ("無効", "skipped", "failed") else "有効")
        else:
            st_val = t.get("status") or "pending"
            self.post_status_var.set(st_val if st_val in ("pending", "posted", "skipped") else "pending")

    def add_post_row(self):
        text = self.post_text_widget.get("1.0", tk.END).strip()
        if not text:
            messagebox.showwarning("入力確認", "文章またはプロンプトを入力してください。")
            return
        default_st = "有効" if self._is_current_ai_sheet else "pending"
        tweets = list(self._theme_tweets_cache)
        tweets.append({
            "no": len(tweets) + 1,
            "text": text,
            "post_time": self.post_ptime_var.get().strip(),
            "image": self.post_img_var.get().strip(),
            "status": self.post_status_var.get().strip() or default_st,
            "delete_time": self.post_del_var.get().strip(),
            "posted_at": "",
        })
        self._save_theme_sheet_back(self._collect_theme_settings_from_ui(), tweets)

    def update_post_row(self):
        if self._selected_post_index is None or not (0 <= self._selected_post_index < len(self._theme_tweets_cache)):
            messagebox.showinfo("選択確認", "上の表から編集する行を選択してください。")
            return
        text = self.post_text_widget.get("1.0", tk.END).strip()
        if not text:
            messagebox.showwarning("入力確認", "文章またはプロンプトを入力してください。")
            return
        tweets = list(self._theme_tweets_cache)
        old = tweets[self._selected_post_index]
        default_st = "有効" if self._is_current_ai_sheet else "pending"
        new_st = self.post_status_var.get().strip() or default_st
        tweets[self._selected_post_index] = {
            "no": old.get("no") or (self._selected_post_index + 1),
            "text": text,
            "post_time": self.post_ptime_var.get().strip(),
            "image": self.post_img_var.get().strip(),
            "status": new_st,
            "delete_time": self.post_del_var.get().strip(),
            "posted_at": "" if (not self._is_current_ai_sheet and new_st == "pending") else old.get("posted_at", ""),
        }
        self._save_theme_sheet_back(self._collect_theme_settings_from_ui(), tweets)

    def delete_post_row(self):
        if self._selected_post_index is None or not (0 <= self._selected_post_index < len(self._theme_tweets_cache)):
            messagebox.showinfo("選択確認", "削除する行を選択してください。")
            return
        tweets = list(self._theme_tweets_cache)
        tweets.pop(self._selected_post_index)
        for i, item in enumerate(tweets, 1):
            item["no"] = i
        self._save_theme_sheet_back(self._collect_theme_settings_from_ui(), tweets)

    # --------------------------------------------------
    # Tab 3: Chromeプロファイル管理
    # --------------------------------------------------
    def _build_profiles_tab(self):
        container = tk.Frame(self.tab_profiles, bg="#0f172a", padx=8, pady=8)
        container.pack(fill=tk.BOTH, expand=True)

        left = tk.Frame(container, bg="#1e293b", padx=12, pady=12, highlightthickness=1, highlightbackground="#334155")
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        hdr = tk.Frame(left, bg="#1e293b")
        hdr.pack(fill=tk.X, pady=(0, 8))
        tk.Label(hdr, text="保存済みプロファイル一覧 (browser_sessions)", font=("Yu Gothic UI", 10, "bold"), fg="#ffffff", bg="#1e293b").pack(side=tk.LEFT)
        tk.Button(hdr, text="↻ 更新", command=self.refresh_profiles, font=("Yu Gothic UI", 9), bg="#334155", fg="#e2e8f0", relief=tk.FLAT, padx=8, pady=2, cursor="hand2").pack(side=tk.RIGHT)
        tk.Button(hdr, text="🔍 ログイン状態チェック", command=self.run_session_check_ui, font=("Yu Gothic UI", 9, "bold"), bg="#7c3aed", fg="#ffffff", relief=tk.FLAT, padx=8, pady=2, cursor="hand2").pack(side=tk.RIGHT, padx=(0, 6))

        list_frame = tk.Frame(left, bg="#1e293b")
        list_frame.pack(fill=tk.BOTH, expand=True)

        self.profile_tree = ttk.Treeview(list_frame, columns=("name", "login", "checked"), show="headings")
        self.profile_tree.heading("name", text="プロファイル名")
        self.profile_tree.heading("login", text="Xログイン状態")
        self.profile_tree.heading("checked", text="最終チェック")
        self.profile_tree.column("name", width=180)
        self.profile_tree.column("login", width=130, anchor=tk.CENTER)
        self.profile_tree.column("checked", width=145, anchor=tk.CENTER)

        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.profile_tree.yview)
        self.profile_tree.configure(yscrollcommand=scrollbar.set)
        self.profile_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.profile_tree.bind("<<TreeviewSelect>>", self.on_select_profile)
        self.profile_tree.bind("<Double-Button-1>", lambda _e: self.launch_chrome_for_profile())

        btn_row_left = tk.Frame(left, bg="#1e293b")
        btn_row_left.pack(fill=tk.X, pady=(10, 0))

        tk.Button(btn_row_left, text="✏️ 名前変更", command=self.rename_selected_profile, font=("Yu Gothic UI", 9, "bold"), bg="#334155", fg="#f8fafc", relief=tk.FLAT, padx=10, pady=6, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btn_row_left, text="🗑️ 選択削除", command=self.delete_selected_profile, font=("Yu Gothic UI", 9, "bold"), bg="#7f1d1d", fg="#fecaca", relief=tk.FLAT, padx=10, pady=6, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btn_row_left, text="📂 保存先フォルダ", command=lambda: self.open_path(self.sessions_root), font=("Yu Gothic UI", 9), bg="#334155", fg="#cbd5e1", relief=tk.FLAT, padx=10, pady=6, cursor="hand2").pack(side=tk.RIGHT)

        right = tk.Frame(container, bg="#1e293b", padx=16, pady=16, width=360, highlightthickness=1, highlightbackground="#334155")
        right.pack(side=tk.RIGHT, fill=tk.Y)
        right.pack_propagate(False)

        tk.Label(right, text="Chrome 手動起動（ログイン・Xプロフィール編集）", font=("Yu Gothic UI", 11, "bold"), fg="#38bdf8", bg="#1e293b", wraplength=320, justify="left").pack(anchor="w")
        tk.Label(
            right,
            text="・一覧からプロファイルを選ぶか、新しい名前を入力してChromeを起動します。\n"
                 "・GUIやボット停止とは完全独立したプロセスで開くため、ボット停止時に閉じません。\n"
                 "・開いたChromeを「×」で閉じるとセッションが保存され、自動投稿ボットに引き継がれます。",
            font=("Yu Gothic UI", 9),
            fg="#cbd5e1",
            bg="#1e293b",
            justify="left",
            wraplength=320,
        ).pack(anchor="w", pady=(8, 14))

        tk.Label(right, text="プロファイル名（@なしID推奨 例: wqwq1320）", font=("Yu Gothic UI", 9, "bold"), fg="#e2e8f0", bg="#1e293b").pack(anchor="w")
        self.profile_name_var = tk.StringVar()
        self.entry_profile_name = tk.Entry(
            right, textvariable=self.profile_name_var, font=("Consolas", 11),
            bg="#0b1220", fg="#ffffff", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#475569",
        )
        self.entry_profile_name.pack(fill=tk.X, ipady=6, pady=(4, 12))

        tk.Button(
            right, text="🌐 このプロファイルで Chrome を開く", command=self.launch_chrome_for_profile,
            font=("Yu Gothic UI", 10, "bold"), bg="#0284c7", fg="#ffffff", activebackground="#0ea5e9", relief=tk.FLAT, pady=10, cursor="hand2",
        ).pack(fill=tk.X, pady=(0, 8))

        tk.Button(
            right, text="🤖 AI専用固定窓を開く (_AI_DEDICATED_WINDOW)", command=self.launch_ai_fixed_window,
            font=("Yu Gothic UI", 9, "bold"), bg="#6d28d9", fg="#f5f3ff", activebackground="#7c3aed", relief=tk.FLAT, pady=8, cursor="hand2",
        ).pack(fill=tk.X, pady=(0, 6))
        tk.Label(
            right,
            text="※ AI専用窓は固定ウィンドウとして常時分離維持され、Xアカウント用ブラウザと混ざりません。",
            font=("Yu Gothic UI", 8),
            fg="#c4b5fd",
            bg="#1e293b",
            wraplength=320,
            justify="left",
        ).pack(anchor="w")

    # --------------------------------------------------
    # Tab 4: アカウント情報・Excel一覧
    # --------------------------------------------------
    def _build_accounts_tab(self):
        container = tk.Frame(self.tab_accounts, bg="#0f172a", padx=8, pady=8)
        container.pack(fill=tk.BOTH, expand=True)

        top_card = tk.Frame(container, bg="#1e293b", padx=12, pady=12, highlightthickness=1, highlightbackground="#334155")
        top_card.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        hdr = tk.Frame(top_card, bg="#1e293b")
        hdr.pack(fill=tk.X, pady=(0, 6))
        tk.Label(hdr, text="アカウント情報.xlsx 管理", font=("Yu Gothic UI", 10, "bold"), fg="#ffffff", bg="#1e293b").pack(side=tk.LEFT)
        tk.Button(hdr, text="📊 アカウント情報.xlsx をExcelで開く", command=lambda: self.open_path(os.path.join(self.app_dir, "アカウント情報.xlsx")), font=("Yu Gothic UI", 9), bg="#065f46", fg="#d1fae5", relief=tk.FLAT, padx=10, pady=3, cursor="hand2").pack(side=tk.RIGHT)
        tk.Button(hdr, text="↻ 再読込", command=self.refresh_accounts, font=("Yu Gothic UI", 9), bg="#334155", fg="#e2e8f0", relief=tk.FLAT, padx=8, pady=3, cursor="hand2").pack(side=tk.RIGHT, padx=(0, 6))

        cols = ("id", "pw", "name", "token", "state", "excel")
        self.acc_tree = ttk.Treeview(top_card, columns=cols, show="headings", height=6)
        for cid, txt, w in [
            ("id", "アカウントID", 140),
            ("pw", "アカウントpw", 110),
            ("name", "アカウント名", 140),
            ("token", "auth_token", 160),
            ("state", "稼働状態", 100),
            ("excel", "対応Excel", 150),
        ]:
            self.acc_tree.heading(cid, text=txt)
            self.acc_tree.column(cid, width=w)
        self.acc_tree.pack(fill=tk.BOTH, expand=True)
        self.acc_tree.bind("<<TreeviewSelect>>", self.on_select_account)

        form = tk.Frame(top_card, bg="#1e293b", pady=8)
        form.pack(fill=tk.X)

        self.acc_id_var = tk.StringVar()
        self.acc_pw_var = tk.StringVar()
        self.acc_name_var = tk.StringVar()
        self.acc_tok_var = tk.StringVar()

        for lbl, var, w in [
            ("ID:", self.acc_id_var, 15),
            ("PW:", self.acc_pw_var, 13),
            ("表示名:", self.acc_name_var, 15),
            ("auth_token:", self.acc_tok_var, 18),
        ]:
            tk.Label(form, text=lbl, fg="#cbd5e1", bg="#1e293b", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT, padx=(0, 3))
            tk.Entry(form, textvariable=var, width=w, bg="#0b1220", fg="#ffffff", insertbackground="#ffffff", relief=tk.FLAT, highlightthickness=1, highlightbackground="#475569").pack(side=tk.LEFT, padx=(0, 8), ipady=3)

        tk.Button(form, text="＋ 追加/上書き", command=self.save_account_row, font=("Yu Gothic UI", 9, "bold"), bg="#2563eb", fg="#ffffff", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 5))
        tk.Button(form, text="📄 Excel作成", command=lambda: self.create_new_account_excel(self.acc_id_var.get().strip()), font=("Yu Gothic UI", 9, "bold"), bg="#059669", fg="#ffffff", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 5))
        tk.Button(form, text="🤖 AIポスト作成", command=self.create_ai_post_for_selected_account, font=("Yu Gothic UI", 9, "bold"), bg="#7c3aed", fg="#ffffff", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 5))
        tk.Button(form, text="削除", command=self.delete_account_row, font=("Yu Gothic UI", 9, "bold"), bg="#7f1d1d", fg="#fecaca", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT)

        bot_card = tk.Frame(container, bg="#1e293b", padx=12, pady=12, highlightthickness=1, highlightbackground="#334155")
        bot_card.pack(fill=tk.BOTH, expand=True)

        bhdr = tk.Frame(bot_card, bg="#1e293b")
        bhdr.pack(fill=tk.X, pady=(0, 6))
        tk.Label(bhdr, text="投稿用 Excelファイル一覧 (テーマ別シート)", font=("Yu Gothic UI", 10, "bold"), fg="#ffffff", bg="#1e293b").pack(side=tk.LEFT)
        tk.Button(bhdr, text="🎨 全Excelをテーマ形式＆色付けに更新", command=self.run_excel_theme_updater, font=("Yu Gothic UI", 9, "bold"), bg="#d97706", fg="#ffffff", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.RIGHT)
        tk.Button(bhdr, text="📊 選択したExcelを開く", command=self.open_selected_excel, font=("Yu Gothic UI", 9, "bold"), bg="#059669", fg="#ffffff", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.RIGHT, padx=(0, 6))

        self.excel_listbox = tk.Listbox(
            bot_card, height=5, font=("Consolas", 10), bg="#0b1220", fg="#e2e8f0",
            selectbackground="#2563eb", selectforeground="#ffffff", borderwidth=0, highlightthickness=1, highlightbackground="#334155",
        )
        self.excel_listbox.pack(fill=tk.BOTH, expand=True)
        self.excel_listbox.bind("<Double-Button-1>", lambda _e: self.open_selected_excel())

    # --------------------------------------------------
    # Tab 5: 画像＆クールダウン管理
    # --------------------------------------------------
    def _build_images_tab(self):
        container = tk.Frame(self.tab_images, bg="#0f172a", padx=8, pady=8)
        container.pack(fill=tk.BOTH, expand=True)

        top_bar = tk.Frame(container, bg="#1e293b", padx=10, pady=8, highlightthickness=1, highlightbackground="#334155")
        top_bar.pack(fill=tk.X, pady=(0, 8))

        tk.Button(top_bar, text="↻ 画像・履歴更新", command=self.refresh_image_folders, font=("Yu Gothic UI", 9, "bold"), bg="#334155", fg="#f8fafc", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(top_bar, text="📂 imagesフォルダを開く", command=lambda: self.open_subfolder("images"), font=("Yu Gothic UI", 9), bg="#065f46", fg="#d1fae5", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(top_bar, text="➕ 画像ファイルをコピー追加", command=self.copy_images_to_selected_folder, font=("Yu Gothic UI", 9, "bold"), bg="#0284c7", fg="#ffffff", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(top_bar, text="🗑️ クールダウン履歴リセット", command=self.reset_image_history, font=("Yu Gothic UI", 9, "bold"), bg="#7f1d1d", fg="#fecaca", relief=tk.FLAT, padx=10, pady=4, cursor="hand2").pack(side=tk.RIGHT)

        body = tk.Frame(container, bg="#0f172a")
        body.pack(fill=tk.BOTH, expand=True)

        left = tk.Frame(body, bg="#1e293b", padx=10, pady=10, width=250, highlightthickness=1, highlightbackground="#334155")
        left.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 8))
        left.pack_propagate(False)

        tk.Label(left, text="画像フォルダ (images/)", fg="#ffffff", bg="#1e293b", font=("Yu Gothic UI", 9, "bold")).pack(anchor="w", pady=(0, 6))
        self.img_folder_listbox = tk.Listbox(
            left, font=("Consolas", 10), bg="#0b1220", fg="#f8fafc",
            selectbackground="#2563eb", selectforeground="#ffffff", borderwidth=0, highlightthickness=1, highlightbackground="#334155",
        )
        self.img_folder_listbox.pack(fill=tk.BOTH, expand=True)
        self.img_folder_listbox.bind("<<ListboxSelect>>", lambda _e: self.on_select_image_folder())

        right = tk.Frame(body, bg="#1e293b", padx=10, pady=10, highlightthickness=1, highlightbackground="#334155")
        right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        tk.Label(right, text="画像一覧 ＆ クールダウン状態（自垢30日 / 他垢7日）", fg="#38bdf8", bg="#1e293b", font=("Yu Gothic UI", 9, "bold")).pack(anchor="w", pady=(0, 6))

        self.img_tree = ttk.Treeview(right, columns=("fname", "count", "cd", "last"), show="headings", height=10)
        for cid, lbl, w in [
            ("fname", "画像ファイル名", 240),
            ("count", "使用回数", 75),
            ("cd", "クールダウン状況", 230),
            ("last", "最終使用", 150),
        ]:
            self.img_tree.heading(cid, text=lbl)
            self.img_tree.column(cid, width=w, anchor=tk.CENTER if cid in ("count", "last") else tk.W)
        self.img_tree.pack(fill=tk.BOTH, expand=True, pady=(0, 8))
        self.img_tree.bind("<Double-Button-1>", lambda _e: self.open_selected_image_file())

        prev_row = tk.Frame(right, bg="#0b1220", height=160, highlightthickness=1, highlightbackground="#334155")
        prev_row.pack(fill=tk.X)
        prev_row.pack_propagate(False)
        self.img_preview_lbl = tk.Label(prev_row, text="画像を選択するとプレビュー表示（ダブルクリックで外部ビューア）", fg="#94a3b8", bg="#0b1220", font=("Yu Gothic UI", 9))
        self.img_preview_lbl.pack(fill=tk.BOTH, expand=True)
        self.img_tree.bind("<<TreeviewSelect>>", lambda _e: self._preview_selected_image_tree())

    def refresh_image_folders(self):
        if not hasattr(self, "img_folder_listbox"):
            return
        self._dirty_tabs.discard("images")
        self.img_folder_listbox.delete(0, tk.END)
        folders = ["."]
        if os.path.isdir(self.images_root):
            for entry in sorted(os.listdir(self.images_root)):
                if os.path.isdir(os.path.join(self.images_root, entry)):
                    folders.append(entry)
        for f in folders:
            self.img_folder_listbox.insert(tk.END, "(images直下)" if f == "." else f)
        if folders:
            self.img_folder_listbox.selection_set(0)
            self.on_select_image_folder()

    def _get_selected_images_dir(self) -> str:
        sel = self.img_folder_listbox.curselection()
        if not sel:
            return self.images_root
        val = self.img_folder_listbox.get(sel[0])
        return self.images_root if val == "(images直下)" else os.path.join(self.images_root, val)

    def on_select_image_folder(self):
        target_dir = self._get_selected_images_dir()
        for iid in self.img_tree.get_children():
            self.img_tree.delete(iid)
        history = read_json_safe(os.path.join(self.app_dir, "image_history.json"), {})
        if not isinstance(history, dict):
            history = {}

        exts = ("*.jpg", "*.jpeg", "*.png", "*.webp", "*.gif")
        files = []
        for ex in exts:
            files.extend(glob.glob(os.path.join(target_dir, ex)))
            files.extend(glob.glob(os.path.join(target_dir, ex.upper())))
        files = sorted(set(files))
        now = datetime.now()

        for fp in files:
            fn = os.path.basename(fp)
            recs = history.get(fn, [])
            last_str = "-"
            cd_msgs = []
            if recs:
                try:
                    latest = max(recs, key=lambda r: r.get("used_at", ""))
                    last_str = f"{latest.get('used_at', '')} (@{latest.get('account', '')})"
                    for r in recs:
                        dt = datetime.strptime(r["used_at"], "%Y-%m-%d %H:%M:%S")
                        diff_d = (now - dt).total_seconds() / 86400.0
                        if diff_d < IMAGE_COOLDOWN_SAME_DAYS:
                            cd_msgs.append(f"@{r.get('account')}({int(IMAGE_COOLDOWN_SAME_DAYS - diff_d)}日待)")
                except Exception:
                    pass
            cd_str = ", ".join(cd_msgs[:2]) if cd_msgs else "🟢 使用可"
            self.img_tree.insert("", tk.END, values=(fn, len(recs), cd_str, last_str), tags=(fp,))

    def _preview_selected_image_tree(self):
        sel = self.img_tree.selection()
        if not sel:
            return
        tags = self.img_tree.item(sel[0], "tags")
        if not tags:
            return
        self._load_image_into_label(tags[0], self.img_preview_lbl, max_w=420, max_h=145, is_img_tab=True)

    def open_selected_image_file(self):
        sel = self.img_tree.selection()
        if not sel:
            return
        tags = self.img_tree.item(sel[0], "tags")
        if tags:
            self.open_path(tags[0])

    def copy_images_to_selected_folder(self):
        target_dir = self._get_selected_images_dir()
        os.makedirs(target_dir, exist_ok=True)
        paths = filedialog.askopenfilenames(
            title="追加する画像を選択（複数可）",
            filetypes=[("Image files", "*.png *.jpg *.jpeg *.webp *.gif"), ("All files", "*.*")],
        )
        if not paths:
            return
        cnt = 0
        for src in paths:
            try:
                shutil.copy2(src, os.path.join(target_dir, os.path.basename(src)))
                cnt += 1
            except Exception:
                pass
        self.on_select_image_folder()
        messagebox.showinfo("コピー完了", f"{cnt} 件の画像を {os.path.relpath(target_dir, self.app_dir)} に追加しました。")

    def reset_image_history(self):
        p = os.path.join(self.app_dir, "image_history.json")
        if not os.path.exists(p):
            messagebox.showinfo("履歴なし", "クールダウン履歴 (image_history.json) はまだありません。")
            return
        if not messagebox.askyesno("リセット確認", "image_history.json の画像クールダウン履歴をすべてリセットしますか？"):
            return
        try:
            with open(p, "w", encoding="utf-8") as f:
                json.dump({}, f)
            self.on_select_image_folder()
            messagebox.showinfo("完了", "画像クールダウン履歴をリセットしました。")
        except Exception as e:
            messagebox.showerror("エラー", str(e))

    # --------------------------------------------------
    # Tab 6: ログ＆スクショビューア
    # --------------------------------------------------
    def _build_logs_tab(self):
        container = tk.Frame(self.tab_logs, bg="#0f172a", padx=8, pady=8)
        container.pack(fill=tk.BOTH, expand=True)

        paned = tk.PanedWindow(container, orient=tk.HORIZONTAL, bg="#0f172a", sashwidth=6, sashrelief=tk.FLAT)
        paned.pack(fill=tk.BOTH, expand=True)

        # Left Pane: Per-account Log viewer + Live output
        left = tk.Frame(paned, bg="#1e293b", padx=8, pady=8, highlightthickness=1, highlightbackground="#334155")
        paned.add(left, minsize=460, stretch="always")

        lbar = tk.Frame(left, bg="#1e293b")
        lbar.pack(fill=tk.X, pady=(0, 6))

        tk.Label(lbar, text="ログ表示:", font=("Yu Gothic UI", 9, "bold"), fg="#f8fafc", bg="#1e293b").pack(side=tk.LEFT)
        self.log_source_var = tk.StringVar(value="(リアルタイム出力)")
        self.log_source_combo = ttk.Combobox(lbar, textvariable=self.log_source_var, state="readonly", width=22)
        self.log_source_combo.pack(side=tk.LEFT, padx=(4, 6))
        self.log_source_combo.bind("<<ComboboxSelected>>", lambda _e: self.reload_log_view())

        self.log_err_only_var = tk.BooleanVar(value=False)
        tk.Checkbutton(
            lbar, text="エラー/警告のみ", variable=self.log_err_only_var, command=self.reload_log_view,
            fg="#fbbf24", bg="#1e293b", selectcolor="#0b1220", activebackground="#1e293b", activeforeground="#fbbf24", font=("Yu Gothic UI", 8)
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(lbar, text="📂 logフォルダ", command=lambda: self.open_subfolder("log"), font=("Yu Gothic UI", 8), bg="#334155", fg="#e2e8f0", relief=tk.FLAT, padx=7, pady=3, cursor="hand2").pack(side=tk.RIGHT)
        tk.Button(lbar, text="↻ 更新", command=lambda: [self.refresh_log_file_list(), self.reload_log_view()], font=("Yu Gothic UI", 8), bg="#334155", fg="#e2e8f0", relief=tk.FLAT, padx=7, pady=3, cursor="hand2").pack(side=tk.RIGHT, padx=(0, 4))
        tk.Button(lbar, text="消去", command=lambda: self.log_text.delete("1.0", tk.END), font=("Yu Gothic UI", 8), bg="#334155", fg="#e2e8f0", relief=tk.FLAT, padx=7, pady=3, cursor="hand2").pack(side=tk.RIGHT, padx=(0, 4))

        self.log_text = scrolledtext.ScrolledText(
            left, bg="#020617", fg="#e2e8f0", font=("Consolas", 9),
            insertbackground="#ffffff", borderwidth=0, highlightthickness=1, highlightbackground="#334155",
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
        self.log_text.tag_config("err", foreground="#f87171")
        self.log_text.tag_config("warn", foreground="#fbbf24")
        self.log_text.tag_config("ok", foreground="#34d399")
        self.log_text.tag_config("info_hi", foreground="#38bdf8")

        # Right Pane: Per-account Screenshot viewer
        right = tk.Frame(paned, bg="#1e293b", padx=8, pady=8, highlightthickness=1, highlightbackground="#334155")
        paned.add(right, minsize=340)

        rbar = tk.Frame(right, bg="#1e293b")
        rbar.pack(fill=tk.X, pady=(0, 6))
        tk.Label(rbar, text="スクショ:", font=("Yu Gothic UI", 9, "bold"), fg="#f8fafc", bg="#1e293b").pack(side=tk.LEFT)
        self.ss_acc_var = tk.StringVar(value="(すべて)")
        self.ss_acc_combo = ttk.Combobox(rbar, textvariable=self.ss_acc_var, state="readonly", width=16)
        self.ss_acc_combo.pack(side=tk.LEFT, padx=(4, 4))
        self.ss_acc_combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh_screenshot_list())

        tk.Button(rbar, text="📸 フォルダ", command=lambda: self.open_subfolder("screenshots"), font=("Yu Gothic UI", 8), bg="#334155", fg="#e2e8f0", relief=tk.FLAT, padx=6, pady=3, cursor="hand2").pack(side=tk.RIGHT)
        tk.Button(rbar, text="↻", command=self.refresh_screenshot_accounts, font=("Yu Gothic UI", 8), bg="#334155", fg="#e2e8f0", relief=tk.FLAT, padx=6, pady=3, cursor="hand2").pack(side=tk.RIGHT, padx=(0, 4))

        self.ss_listbox = tk.Listbox(
            right, height=8, font=("Consolas", 9), bg="#0b1220", fg="#e2e8f0",
            selectbackground="#2563eb", selectforeground="#ffffff", borderwidth=0, highlightthickness=1, highlightbackground="#334155",
        )
        self.ss_listbox.pack(fill=tk.X, pady=(0, 6))
        self.ss_listbox.bind("<<ListboxSelect>>", lambda _e: self.preview_selected_screenshot())
        self.ss_listbox.bind("<Double-Button-1>", lambda _e: self.open_selected_screenshot())

        prev_frame = tk.Frame(right, bg="#020617", highlightthickness=1, highlightbackground="#334155")
        prev_frame.pack(fill=tk.BOTH, expand=True)
        self.ss_preview_lbl = tk.Label(
            prev_frame, text="一覧からスクショを選択すると\nここにプレビュー表示されます\n（ダブルクリックで実寸表示）",
            fg="#94a3b8", bg="#020617", font=("Yu Gothic UI", 9), justify=tk.CENTER
        )
        self.ss_preview_lbl.pack(fill=tk.BOTH, expand=True)

        self._ss_paths: list[str] = []

    def refresh_log_file_list(self):
        if not hasattr(self, "log_source_combo"):
            return
        self._dirty_tabs.discard("logs")
        items = ["(リアルタイム出力)"]
        if os.path.isdir(self.log_root):
            for fn in sorted(os.listdir(self.log_root)):
                if fn.endswith(".log"):
                    items.append(fn)
        self.log_source_combo["values"] = items
        if self.log_source_var.get() not in items:
            self.log_source_var.set("(リアルタイム出力)")

    def _insert_colored_log_line(self, line: str):
        tag = None
        if "[CRITICAL]" in line or "[ERROR]" in line or "エラー" in line or "凍結" in line:
            tag = "err"
        elif "[WARNING]" in line or "⚠️" in line or "リトライ" in line:
            tag = "warn"
        elif "送信完了" in line or "✅" in line or "posted" in line:
            tag = "ok"
        elif "📸" in line or "🧪" in line or "🔎" in line:
            tag = "info_hi"
        if tag:
            self.log_text.insert(tk.END, line, tag)
        else:
            self.log_text.insert(tk.END, line)

    def reload_log_view(self):
        src = self.log_source_var.get()
        if src == "(リアルタイム出力)":
            return
        path = os.path.join(self.log_root, src)
        self.log_text.delete("1.0", tk.END)
        if not os.path.isfile(path):
            return
        err_only = self.log_err_only_var.get()
        try:
            with open(path, "r", encoding="utf-8", errors="replace") as f:
                lines = f.readlines()[-1000:]
            for ln in lines:
                if err_only and not any(k in ln for k in ("[ERROR]", "[CRITICAL]", "[WARNING]", "エラー", "凍結", "⚠️", "❌")):
                    continue
                self._insert_colored_log_line(ln)
            self.log_text.see(tk.END)
        except Exception as e:
            self.log_text.insert(tk.END, f"ログ読込エラー: {e}\n")

    def refresh_screenshot_accounts(self):
        if not hasattr(self, "ss_acc_combo"):
            return
        items = ["(すべて)"]
        if os.path.isdir(self.ss_root):
            for entry in sorted(os.listdir(self.ss_root)):
                if os.path.isdir(os.path.join(self.ss_root, entry)):
                    items.append(entry)
        self.ss_acc_combo["values"] = items
        if self.ss_acc_var.get() not in items:
            self.ss_acc_var.set("(すべて)")
        self.refresh_screenshot_list()

    def refresh_screenshot_list(self):
        self.ss_listbox.delete(0, tk.END)
        self._ss_paths = []
        acc_sel = self.ss_acc_var.get()
        if acc_sel == "(すべて)":
            pattern = os.path.join(self.ss_root, "*", "*.png")
        else:
            pattern = os.path.join(self.ss_root, acc_sel, "*.png")
        files = sorted(glob.glob(pattern), key=os.path.getmtime, reverse=True)[:150]
        for fp in files:
            rel = os.path.relpath(fp, self.ss_root).replace("\\", "/")
            self._ss_paths.append(fp)
            self.ss_listbox.insert(tk.END, rel)

    def _load_image_into_label(self, path: str, label_widget: tk.Label, max_w: int = 380, max_h: int = 320, is_img_tab: bool = False):
        if not os.path.isfile(path):
            return
        try:
            photo = None
            if HAS_PIL:
                img = Image.open(path)
                img.thumbnail((max_w, max_h))
                photo = ImageTk.PhotoImage(img)
            elif path.lower().endswith((".png", ".gif")):
                raw_photo = tk.PhotoImage(file=path)
                w, h = raw_photo.width(), raw_photo.height()
                scale = max(1, (w + max_w - 1) // max_w, (h + max_h - 1) // max_h)
                photo = raw_photo.subsample(scale, scale) if scale > 1 else raw_photo

            if photo is not None:
                if is_img_tab:
                    self._img_preview_ref = photo
                else:
                    self._preview_photo_ref = photo
                label_widget.config(image=photo, text="")
            else:
                label_widget.config(image="", text=f"{os.path.basename(path)}\n(ダブルクリックで外部ビューア表示)")
        except Exception:
            label_widget.config(image="", text=f"{os.path.basename(path)}\n(プレビュー非対応・ダブルクリックで開く)")

    def preview_selected_screenshot(self):
        sel = self.ss_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        if 0 <= idx < len(self._ss_paths):
            self._load_image_into_label(self._ss_paths[idx], self.ss_preview_lbl, max_w=420, max_h=380, is_img_tab=False)

    def open_selected_screenshot(self):
        sel = self.ss_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        if 0 <= idx < len(self._ss_paths):
            self.open_path(self._ss_paths[idx])

    # --------------------------------------------------
    # Bot Start / Stop / Logging
    # --------------------------------------------------
    def append_log(self, line: str):
        self.log_queue.put(line)

    def _poll_log_queue(self):
        inserted = 0
        max_batch = 200
        is_rt = self.log_source_var.get() == "(リアルタイム出力)"
        err_only = self.log_err_only_var.get()
        try:
            while inserted < max_batch:
                line = self.log_queue.get_nowait()
                if is_rt:
                    if err_only and not any(k in line for k in ("[ERROR]", "[CRITICAL]", "[WARNING]", "エラー", "凍結", "⚠️", "❌")):
                        continue
                    self._insert_colored_log_line(line)
                    inserted += 1
        except queue.Empty:
            pass
        if inserted > 0:
            try:
                end_line = int(self.log_text.index("end-1c").split(".")[0])
                if end_line > 3000:
                    self.log_text.delete("1.0", f"{end_line - 2500}.0")
            except Exception:
                pass
            self.log_text.see(tk.END)
        self.root.after(120, self._poll_log_queue)

    def open_subfolder(self, folder_name: str):
        target = os.path.join(self.app_dir, folder_name)
        try:
            os.makedirs(target, exist_ok=True)
        except Exception:
            pass
        self.open_path(target)

    def _status_poll_worker(self):
        """重いファイル・ローカルHTTPポート確認はすべてバックグラウンドスレッドで実行しGUIフリーズを完全に防ぐ"""
        status_path = os.path.join(self.app_dir, "bot_status.json")
        while not self._closing.is_set():
            try:
                ext_alive = check_any_bot_running_fast(self.app_dir)
                ai_alive = ai_post_engine.is_ai_window_alive() if HAS_AI_ENGINE else False
                if os.path.exists(status_path):
                    mtime = os.path.getmtime(status_path)
                    if mtime != self._bot_status_mtime:
                        self._bot_status_mtime = mtime
                        parsed = read_json_safe(status_path, {})
                        if isinstance(parsed, dict):
                            self._bot_status_cache = parsed
                else:
                    self._bot_status_mtime = -1.0
                    self._bot_status_cache = {}
                snap = {
                    "ext_alive": ext_alive,
                    "ai_alive": ai_alive,
                    "status_json": dict(self._bot_status_cache),
                }
                with self._status_snapshot_lock:
                    self._latest_status_snapshot = snap
                    self._last_ai_alive = ai_alive
            except Exception:
                pass
            for _ in range(8):
                if self._closing.is_set():
                    return
                time.sleep(0.25)

    def _update_status_badge(self):
        internal_alive = self.bot_proc is not None and self.bot_proc.poll() is None
        with self._status_snapshot_lock:
            snap = self._latest_status_snapshot

        if internal_alive:
            self.external_running = True
            badge_state = ("● ボット稼働中 (GUI監視)", "#bbf7d0", "#065f46")
        else:
            if self.bot_proc is not None:
                self.bot_proc = None
            ext = bool(snap["ext_alive"]) if snap is not None else self.external_running
            self.external_running = ext
            if ext:
                badge_state = ("● ボット稼働中 (外部起動)", "#fde68a", "#92400e")
            else:
                badge_state = ("● 停止中", "#cbd5e1", "#334155")

        if badge_state != self._last_badge_state:
            self._last_badge_state = badge_state
            self.status_badge.config(text=badge_state[0], fg=badge_state[1], bg=badge_state[2])

        if HAS_AI_ENGINE and hasattr(self, "ai_win_badge"):
            ai_alive = bool(snap["ai_alive"]) if snap is not None else self._last_ai_alive
            if ai_alive != self._last_ai_badge_state:
                self._last_ai_badge_state = ai_alive
                if ai_alive:
                    self.ai_win_badge.config(text="🤖 AI窓: 起動中(固定)", fg="#ddd6fe", bg="#6d28d9")
                else:
                    self.ai_win_badge.config(text="🤖 AI窓: 待機中", fg="#cbd5e1", bg="#312e81")

        if snap is not None:
            self._refresh_dashboard_countdowns_only(snap.get("status_json"))

    def _poll_bot_status(self):
        if not self._closing.is_set():
            self._update_status_badge()
            self.root.after(1000, self._poll_bot_status)

    def _launch_bot_subprocess(self, cmd: list[str], start_banner: str, on_done=None):
        stop_flag = os.path.join(self.app_dir, "stop_bot.flag")
        if os.path.exists(stop_flag):
            try:
                os.remove(stop_flag)
            except Exception:
                pass
        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        try:
            self.bot_proc = subprocess.Popen(
                cmd,
                cwd=self.app_dir,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                stdin=subprocess.DEVNULL,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                env=env,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            self.log_source_var.set("(リアルタイム出力)")
            self.append_log(start_banner)
            threading.Thread(target=self._reader_thread, args=(self.bot_proc, on_done), daemon=True).start()
            self.notebook.select(self.tab_logs)
            self._update_status_badge()
        except Exception as e:
            messagebox.showerror("起動エラー", f"ボットの起動に失敗しました:\n{e}")

    def start_bot(self):
        if self.bot_proc is not None and self.bot_proc.poll() is None:
            messagebox.showinfo("稼働中", "すでにボットは稼働中です。")
            return
        if check_any_bot_running_fast(self.app_dir):
            if not messagebox.askyesno("確認", "すでに別の画面でボットが動いています。安全停止してからGUIから再起動しますか？"):
                return
            request_graceful_stop(self.app_dir)
            for _ in range(16):
                if not check_any_bot_running_fast(self.app_dir):
                    break
                time.sleep(0.25)
            if check_any_bot_running_fast(self.app_dir):
                kill_external_bots_on_windows()
                time.sleep(0.4)

        py_script = os.path.join(self.app_dir, "auto_tweet_playwright.py")
        exe_path = os.path.join(self.app_dir, "X_AutoTweetBot.exe")
        if os.path.isfile(py_script):
            cmd = [find_python_cli(), "-u", py_script]
        elif os.path.isfile(exe_path):
            cmd = [exe_path]
        else:
            messagebox.showerror("エラー", "auto_tweet_playwright.py も X_AutoTweetBot.exe も見つかりません。")
            return

        self._launch_bot_subprocess(cmd, "\n=== 自動投稿ボットを開始しました ===\n", on_done=self.refresh_all_views)

    def _reader_thread(self, proc: subprocess.Popen, on_done=None):
        try:
            if proc.stdout:
                for line in proc.stdout:
                    self.append_log(line)
        except Exception:
            pass
        rc = proc.wait()
        self.append_log(f"\n=== 処理終了 (終了コード: {rc}) ===\n")
        if on_done:
            self.root.after(150, on_done)

    def stop_bot(self):
        internal_alive = self.bot_proc is not None and self.bot_proc.poll() is None
        external_alive = check_any_bot_running_fast(self.app_dir)
        if not internal_alive and not external_alive:
            messagebox.showinfo("停止確認", "現在稼働中のボットはありません。（GUIや手動Chromeはそのまま開いた状態です）")
            return

        active_profile_before_stop = get_active_bot_profile(self.app_dir)
        self.btn_stop.config(state=tk.DISABLED, text="停止中...")
        self.status_badge.config(text="● 安全停止中...", fg="#fde68a", bg="#78350f")
        self.append_log("\n🛑 安全停止を指示しました（ボット側の処理区切りを待って静かに終了します）...\n")
        request_graceful_stop(self.app_dir)

        def _worker():
            observed_profile = active_profile_before_stop
            for _ in range(40):
                if not observed_profile:
                    observed_profile = get_active_bot_profile(self.app_dir)
                i_alive = self.bot_proc is not None and self.bot_proc.poll() is None
                e_alive = check_any_bot_running_fast(self.app_dir)
                if not i_alive and not e_alive:
                    break
                time.sleep(0.25)

            if self.bot_proc is not None and self.bot_proc.poll() is None:
                try:
                    self.bot_proc.terminate()
                    self.bot_proc.wait(timeout=3)
                except Exception:
                    try:
                        self.bot_proc.kill()
                    except Exception:
                        pass
            self.bot_proc = None

            if check_any_bot_running_fast(self.app_dir):
                kill_external_bots_on_windows()

            for fp in ("stop_bot.flag", "bot_running.pid", "bot_active_profile.txt"):
                p = os.path.join(self.app_dir, fp)
                try:
                    if os.path.exists(p):
                        os.remove(p)
                except Exception:
                    pass

            self.root.after(0, lambda prof=observed_profile: self._on_stop_finished(prof))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_stop_finished(self, stopped_bot_profile: str = ""):
        self.btn_stop.config(state=tk.NORMAL, text="■ ボット停止")
        self._update_status_badge()
        self.refresh_log_file_list()
        self.refresh_screenshot_accounts()
        self.refresh_dashboard()
        self.append_log("🛑 ボットを安全に停止しました。\n")
        if stopped_bot_profile:
            reopen = messagebox.askyesno(
                "停止完了",
                f"自動投稿ボットを安全に停止しました。\n\n"
                f"※ ボットが自動投稿用に開いていた「{stopped_bot_profile}」のブラウザ（画像非表示モード）は、プロファイルロック解除のため安全に終了しました。\n"
                f"（GUI画面や、手動で開いていた別プロファイルのChromeは閉じずに残ります）\n\n"
                f"このまま「{stopped_bot_profile}」を手動編集用の通常Chromeとして開き直しますか？",
            )
            if reopen:
                self._spawn_manual_chrome(stopped_bot_profile)
        else:
            messagebox.showinfo(
                "停止完了",
                "自動投稿ボットを安全に停止しました。\n\n※ このGUIウィンドウや、手動で開いたChromeウィンドウは閉じずにそのまま維持されます。",
            )

    # --------------------------------------------------
    # Chrome Profile Management Methods
    # --------------------------------------------------
    def refresh_profiles(self):
        if not hasattr(self, "profile_tree"):
            return
        self._dirty_tabs.discard("profiles")
        children = self.profile_tree.get_children()
        if children:
            self.profile_tree.delete(*children)
        if not os.path.isdir(self.sessions_root):
            return
        sess_status = read_json_safe(os.path.join(self.app_dir, "session_status.json"), {})
        if not isinstance(sess_status, dict):
            sess_status = {}
        for entry in sorted(os.listdir(self.sessions_root)):
            if os.path.isdir(os.path.join(self.sessions_root, entry)):
                if HAS_AI_ENGINE and entry == ai_post_engine.AI_WINDOW_PROFILE_NAME:
                    alive = self._last_ai_alive
                    self.profile_tree.insert(
                        "", tk.END,
                        values=(entry, "🤖 AI専用固定窓(起動中)" if alive else "🤖 AI専用固定窓(待機)", f"CDP:{ai_post_engine.AI_WINDOW_CDP_PORT}")
                    )
                    continue
                cid = entry.lstrip("_").lower()
                st_obj = sess_status.get(cid, {})
                st_txt = st_obj.get("status", "未チェック") if isinstance(st_obj, dict) else "未チェック"
                chk_txt = st_obj.get("checked_at", "-") if isinstance(st_obj, dict) else "-"
                self.profile_tree.insert("", tk.END, values=(entry, st_txt, chk_txt))

    def on_select_profile(self, _event=None):
        sel = self.profile_tree.selection()
        if not sel:
            return
        vals = self.profile_tree.item(sel[0], "values")
        if vals:
            self.profile_name_var.set(str(vals[0]).lstrip("_"))

    def _resolve_profile_dir(self, clean_name: str) -> tuple[str, bool]:
        exact_dir = os.path.join(self.sessions_root, clean_name)
        underscore_dir = os.path.join(self.sessions_root, f"_{clean_name}")
        if os.path.exists(exact_dir):
            return os.path.abspath(exact_dir), True
        if os.path.exists(underscore_dir):
            return os.path.abspath(underscore_dir), True
        os.makedirs(exact_dir, exist_ok=True)
        return os.path.abspath(exact_dir), False

    def _get_bot_cli_prefix(self) -> list[str] | None:
        py_script = os.path.join(self.app_dir, "auto_tweet_playwright.py")
        exe_path = os.path.join(self.app_dir, "X_AutoTweetBot.exe")
        if os.path.isfile(py_script):
            return [find_python_cli(), "-u", py_script]
        if os.path.isfile(exe_path):
            return [exe_path]
        return None

    def _run_bot_utility_blocking(self, extra_args: list[str], timeout: int = 50) -> tuple[bool, str]:
        prefix = self._get_bot_cli_prefix()
        if not prefix:
            return False, "auto_tweet_playwright.py / X_AutoTweetBot.exe が見つかりません。"
        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        try:
            res = subprocess.run(
                prefix + list(extra_args),
                cwd=self.app_dir,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
                env=env,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            out = ((res.stdout or "") + "\n" + (res.stderr or "")).strip()
            return res.returncode == 0, out
        except Exception as e:
            return False, str(e)

    def _watch_manual_chrome_and_capture(self, proc: subprocess.Popen, clean_name: str, profile_dir: str):
        try:
            proc.wait()
        except Exception:
            return
        if self._closing.is_set() or self._exit_cleaned:
            return
        time.sleep(0.5)
        # ロックファイルがまだ残っている場合は別プロセスが開いているためスキップ
        if HAS_PORTABILITY and account_portability.is_profile_locked_or_open(self.app_dir, profile_dir, clean_name):
            return
        self.append_log(f"💾 [{clean_name}] 手動Chrome終了を検知しました。portable_session.json を自動確認・保存しています...\n")
        ok, out = self._run_bot_utility_blocking(["--save-session", clean_name], timeout=45)
        if ok:
            self.append_log(f"✅ [{clean_name}] 手動ログイン後のポータブルセッション確認が完了しました。\n")
        else:
            self.append_log(f"⚠️ [{clean_name}] ポータブルセッション確認完了: {out.splitlines()[-1] if out else ''}\n")
        if not self._closing.is_set():
            self.root.after(0, lambda: (self.refresh_profiles(), self._dirty_tabs.add("profiles")))

    def _launch_chrome_process_now(self, chrome_exe: str, profile_dir: str, clean_name: str, existed: bool):
        self.refresh_profiles()
        creationflags = 0
        if sys.platform == "win32":
            creationflags = (
                getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
                | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
            )
        try:
            proc = subprocess.Popen(
                [chrome_exe, f"--user-data-dir={profile_dir}"],
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                close_fds=True,
                creationflags=creationflags,
            )
            self._spawned_chrome_procs.append(proc)
            msg = "既存プロファイル" if existed else "新規プロファイル"
            self.append_log(f"🌐 [{clean_name}] ({msg}) を独立した手動編集用Chromeで開きました。\n")
            threading.Thread(
                target=self._watch_manual_chrome_and_capture,
                args=(proc, clean_name, profile_dir),
                daemon=True,
            ).start()
        except Exception as e:
            messagebox.showerror("Chrome起動エラー", f"Chromeを起動できませんでした:\n{e}")

    def _spawn_manual_chrome(self, clean_name: str):
        if HAS_AI_ENGINE and clean_name == ai_post_engine.AI_WINDOW_PROFILE_NAME:
            self.launch_ai_fixed_window()
            return
        chrome_exe = find_chrome_executable()
        if not chrome_exe:
            messagebox.showerror("エラー", "Google Chrome が見つかりませんでした。")
            return

        profile_dir, existed = self._resolve_profile_dir(clean_name)
        need_rebind = False
        rebind_reason = ""
        if HAS_PORTABILITY:
            need_rebind, rebind_reason = account_portability.should_rebind_profile(profile_dir)

        if need_rebind and self._get_bot_cli_prefix():
            self.append_log(
                f"🔄 [{clean_name}] 環境移行後の初回起動 ({rebind_reason}) のため、portable_session.json から自動再バインドを実行中...\n"
            )

            def _rebind_then_open():
                ok, out = self._run_bot_utility_blocking(["--rebind-profile", clean_name], timeout=55)
                if ok:
                    self.append_log(f"✨ [{clean_name}] DPAPI再バインドが完了しました。通常Chromeを開きます...\n")
                else:
                    self.append_log(f"⚠️ [{clean_name}] 事前再バインド完了({out.splitlines()[-1] if out else '確認'})。通常Chromeを開きます...\n")
                if not self._closing.is_set():
                    self.root.after(0, lambda: self._launch_chrome_process_now(chrome_exe, profile_dir, clean_name, existed))

            threading.Thread(target=_rebind_then_open, daemon=True).start()
            return

        self._launch_chrome_process_now(chrome_exe, profile_dir, clean_name, existed)

    def launch_chrome_for_profile(self):
        raw = self.profile_name_var.get().strip()
        if not raw:
            sel = self.profile_tree.selection()
            if sel:
                raw = str(self.profile_tree.item(sel[0], "values")[0])
        clean = sanitize_profile_name(raw)
        if not clean:
            messagebox.showwarning("入力確認", "プロファイル名を入力するか、一覧から選択してください。")
            return

        bot_alive = (self.bot_proc is not None and self.bot_proc.poll() is None) or check_any_bot_running_fast(self.app_dir)
        active_prof = get_active_bot_profile(self.app_dir) if bot_alive else ""

        if bot_alive:
            if active_prof and active_prof.lower() == clean.lower():
                if not messagebox.askyesno(
                    "同一プロファイル使用中",
                    f"現在ボットが「{clean}」のChromeを使用中です。\n"
                    f"ボットを止めずに同じプロファイルを開くとChromeが統合され、ボット停止時に一緒に閉じてしまいます。\n\n"
                    f"ボットを安全停止してから、独立した手動Chromeで開きますか？",
                ):
                    return
                stop_now = True
            else:
                ans = messagebox.askyesnocancel(
                    "ボット稼働中の確認",
                    "現在自動投稿ボットが稼働中です。\nボットを安全停止してからChromeを開きますか？\n\n"
                    "「はい」= ボットを安全停止してChromeを開く\n"
                    "「いいえ」= ボットを止めずに別プロファイルとしてChromeを開く",
                )
                if ans is None:
                    return
                stop_now = bool(ans)

            if stop_now:
                request_graceful_stop(self.app_dir)
                for _ in range(32):
                    i_alive = self.bot_proc is not None and self.bot_proc.poll() is None
                    if not i_alive and not check_any_bot_running_fast(self.app_dir):
                        break
                    time.sleep(0.25)
                if self.bot_proc is not None and self.bot_proc.poll() is None:
                    self.bot_proc.terminate()
                    self.bot_proc = None
                if check_any_bot_running_fast(self.app_dir):
                    kill_external_bots_on_windows()
                for fp in ("stop_bot.flag", "bot_running.pid", "bot_active_profile.txt"):
                    p = os.path.join(self.app_dir, fp)
                    try:
                        if os.path.exists(p):
                            os.remove(p)
                    except Exception:
                        pass
                self.append_log("\n🛑 プロファイル編集のためボットを安全停止しました。\n")
                self._update_status_badge()

        self._spawn_manual_chrome(clean)

    def rename_selected_profile(self):
        sel = self.profile_tree.selection()
        if not sel:
            messagebox.showinfo("選択", "名前変更するプロファイルを一覧から選択してください。")
            return
        old_name = str(self.profile_tree.item(sel[0], "values")[0])
        new_raw = simpledialog.askstring("プロファイル名変更", f"「{old_name}」の新しいプロファイル名:", initialvalue=old_name, parent=self.root)
        if not new_raw:
            return
        new_name = sanitize_profile_name(new_raw)
        if not new_name or new_name == old_name:
            return
        src = os.path.join(self.sessions_root, old_name)
        dst = os.path.join(self.sessions_root, new_name)
        if os.path.exists(dst):
            messagebox.showerror("重複", f"「{new_name}」はすでに存在します。")
            return
        try:
            os.rename(src, dst)
            self.profile_name_var.set(new_name)
            self.refresh_profiles()
        except Exception as e:
            messagebox.showerror("変更エラー", f"開いているChromeを閉じてから再実行してください。\n{e}")

    def delete_selected_profile(self):
        sel = self.profile_tree.selection()
        if not sel:
            messagebox.showinfo("選択", "削除するプロファイルを一覧から選択してください。")
            return
        name = str(self.profile_tree.item(sel[0], "values")[0])
        if not messagebox.askyesno("削除確認", f"プロファイルフォルダ「{name}」を削除しますか？\n（このプロファイルのログイン情報が消去されます）"):
            return
        target = os.path.join(self.sessions_root, name)
        try:
            shutil.rmtree(target)
            if self.profile_name_var.get().strip() == name.lstrip("_"):
                self.profile_name_var.set("")
            self.refresh_profiles()
        except Exception as e:
            messagebox.showerror("削除エラー", f"Chromeを閉じてから再実行してください。\n{e}")

    # --------------------------------------------------
    # Account Portability (Export / Import .zip)
    # --------------------------------------------------
    def _get_currently_selected_clean_id(self) -> str:
        try:
            cur_key = self._get_tab_key(self.notebook.select())
        except Exception:
            cur_key = ""
        if cur_key == "accounts" and hasattr(self, "acc_tree"):
            sel = self.acc_tree.selection()
            if sel:
                vals = self.acc_tree.item(sel[0], "values")
                if vals:
                    return str(vals[0]).lstrip("@").strip().lower()
        if cur_key == "profiles" and hasattr(self, "profile_tree"):
            sel = self.profile_tree.selection()
            if sel:
                vals = self.profile_tree.item(sel[0], "values")
                if vals:
                    return str(vals[0]).lstrip("_").strip().lower()
        if cur_key == "themes" and hasattr(self, "theme_acc_var"):
            fn = self.theme_acc_var.get().strip()
            if fn and fn.lower().endswith(".xlsx"):
                stem = os.path.splitext(fn)[0]
                if stem.startswith("tweets_"):
                    stem = stem[len("tweets_"):]
                return stem.lstrip("@").strip().lower()
        if hasattr(self, "dash_tree"):
            sel = self.dash_tree.selection()
            if sel:
                vals = self.dash_tree.item(sel[0], "values")
                if vals:
                    return str(vals[0]).lstrip("@").strip().lower()
        return ""

    def _close_profile_processes_safely(self, profile_dir: str | None, clean_id: str) -> None:
        """指定プロファイルを使用中のボット・Chromeだけを安全停止＆ロック解除する"""
        bot_alive = (self.bot_proc is not None and self.bot_proc.poll() is None) or check_any_bot_running_fast(self.app_dir)
        active_prof = get_active_bot_profile(self.app_dir).lower() if bot_alive else ""
        if bot_alive and (not active_prof or active_prof == clean_id.lower()):
            request_graceful_stop(self.app_dir)
            for _ in range(32):
                i_alive = self.bot_proc is not None and self.bot_proc.poll() is None
                if not i_alive and not check_any_bot_running_fast(self.app_dir):
                    break
                time.sleep(0.25)
            if self.bot_proc is not None and self.bot_proc.poll() is None:
                try:
                    self.bot_proc.terminate()
                    self.bot_proc.wait(timeout=2)
                except Exception:
                    pass
                self.bot_proc = None
            if check_any_bot_running_fast(self.app_dir):
                kill_external_bots_on_windows()
            for fp in ("stop_bot.flag", "bot_running.pid", "bot_active_profile.txt"):
                p = os.path.join(self.app_dir, fp)
                try:
                    if os.path.exists(p):
                        os.remove(p)
                except Exception:
                    pass
            self._update_status_badge()

        if profile_dir and os.path.isdir(profile_dir):
            norm_dir = os.path.abspath(profile_dir)
            if sys.platform == "win32":
                escaped = norm_dir.replace("'", "''")
                ps_script = (
                    "$procs = Get-CimInstance Win32_Process | Where-Object { "
                    "  ($_.Name -eq 'chrome.exe' -or $_.Name -eq 'msedge.exe' -or $_.Name -eq 'chromium.exe') -and "
                    f"  $_.CommandLine -like '*{escaped}*' "
                    "}; "
                    "foreach ($p in $procs) { "
                    "  try { & taskkill /PID $p.ProcessId /T /F 2>$null | Out-Null; Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue } catch {} "
                    "}"
                )
                try:
                    subprocess.run(
                        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        timeout=8,
                        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    )
                    time.sleep(0.4)
                except Exception:
                    pass
            if HAS_PORTABILITY:
                for lk in account_portability.PROFILE_LOCK_FILENAMES:
                    lp = os.path.join(norm_dir, lk)
                    if os.path.exists(lp) or os.path.islink(lp):
                        try:
                            os.remove(lp)
                        except Exception:
                            pass

    def export_account_zip_ui(self):
        if not HAS_PORTABILITY:
            messagebox.showerror("エラー", "account_portability.py が見つからないため書き出しできません。")
            return
        accounts = account_portability.list_exportable_accounts(self.app_dir)
        if not accounts:
            messagebox.showinfo("書き出し対象なし", "書き出し可能なアカウントが見つかりません。")
            return

        win = tk.Toplevel(self.root)
        win.title("📤 アカウント書き出し (.zip)")
        win.geometry("760x440")
        win.configure(bg="#0f172a")
        win.transient(self.root)
        win.grab_set()

        tk.Label(
            win,
            text="別PC / VPS（Hyonix等）へそのまま引っ越ししたいアカウントを選択してください",
            fg="#f8fafc", bg="#0f172a", font=("Yu Gothic UI", 10, "bold"), padx=14, pady=10,
        ).pack(anchor="w")

        tk.Label(
            win,
            text="※ 書き出し対象は「account_manifest.json」と「profile/」（キャッシュ・ロック除外 / DPAPI対策の portable_session.json 含む）のみです。",
            fg="#94a3b8", bg="#0f172a", font=("Yu Gothic UI", 8), padx=14,
        ).pack(anchor="w", pady=(0, 8))

        cols = ("account_id", "name", "session", "cookies", "profile")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=11)
        tree.heading("account_id", text="アカウントID")
        tree.heading("name", text="アカウント名")
        tree.heading("session", text="ポータブルセッション")
        tree.heading("cookies", text="Cookie数")
        tree.heading("profile", text="プロファイル")
        tree.column("account_id", width=150)
        tree.column("name", width=150)
        tree.column("session", width=165)
        tree.column("cookies", width=90, anchor="center")
        tree.column("profile", width=150)
        tree.pack(fill=tk.BOTH, expand=True, padx=14, pady=(0, 10))

        preferred_cid = self._get_currently_selected_clean_id()
        preferred_iid = None
        acc_by_cid = {}
        for acc in accounts:
            cid = acc["clean_id"]
            acc_by_cid[cid] = acc
            pdir = acc.get("profile_dir")
            ps = account_portability.read_portable_session(pdir) if pdir else None
            c_cnt = len(ps.get("cookies") or []) if ps else 0
            sess_txt = "あり (移行準備OK)" if ps else "なし (未保存)"
            prof_txt = acc.get("profile_dir_name") if pdir else "(未作成)"
            iid = tree.insert("", tk.END, values=(acc["account_id"], acc["name"], sess_txt, str(c_cnt), prof_txt), tags=(cid,))
            if preferred_cid and cid == preferred_cid:
                preferred_iid = iid

        children = tree.get_children()
        if preferred_iid:
            tree.selection_set(preferred_iid)
            tree.see(preferred_iid)
        elif children:
            tree.selection_set(children[0])

        status_var = tk.StringVar(value="")
        tk.Label(win, textvariable=status_var, fg="#38bdf8", bg="#0f172a", font=("Yu Gothic UI", 9), padx=14).pack(anchor="w")

        btn_f = tk.Frame(win, bg="#0f172a", padx=14, pady=10)
        btn_f.pack(fill=tk.X)

        def _do_export():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("選択確認", "書き出すアカウントを選択してください。", parent=win)
                return
            tags = tree.item(sel[0], "tags")
            cid = tags[0] if tags else ""
            acc = acc_by_cid.get(cid)
            if not acc:
                return

            pdir = acc.get("profile_dir")
            allow_locked = False
            if account_portability.is_profile_locked_or_open(self.app_dir, pdir, cid):
                ans = messagebox.askyesnocancel(
                    "ブラウザ / ボット使用中の確認",
                    f"アカウント「{acc['account_id']}」のプロファイルは現在使用中（Chromeまたはボットが開いている状態）です。\n\n"
                    "「はい」= 使用中のChrome/ボットを安全終了してから書き出す（推奨・セッションも最新化）\n"
                    "「いいえ」= 開いたままロックファイルを避けて書き出す\n"
                    "「キャンセル」= 中止する",
                    parent=win,
                )
                if ans is None:
                    return
                if ans:
                    status_var.set("🔄 使用中のブラウザ/ボットを安全終了し、セッションを最新化しています...")
                    win.update_idletasks()
                    self._close_profile_processes_safely(pdir, cid)
                    if pdir and os.path.isdir(pdir) and self._get_bot_cli_prefix():
                        self._run_bot_utility_blocking(["--save-session", cid], timeout=40)
                else:
                    allow_locked = True
            elif pdir and os.path.isdir(pdir) and not acc.get("has_portable_session") and self._get_bot_cli_prefix():
                # portable_session.json が未生成のプロファイルなら書き出し前に自動生成を試みる
                status_var.set("💾 portable_session.json を生成・確認しています...")
                win.update_idletasks()
                self._run_bot_utility_blocking(["--save-session", cid], timeout=40)

            default_name = f"{cid}_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
            out_path = filedialog.asksaveasfilename(
                parent=win,
                title="書き出し先 .zip ファイルを選択",
                defaultextension=".zip",
                initialfile=default_name,
                filetypes=[("ZIP アーカイブ", "*.zip"), ("All files", "*.*")],
            )
            if not out_path:
                status_var.set("")
                return

            export_btn.config(state=tk.DISABLED)
            status_var.set("📦 ZIPパッケージを作成中（account_manifest.json + profile/ のみ）...")

            def _worker():
                try:
                    manifest = account_portability.export_account_zip(
                        self.app_dir,
                        cid,
                        out_path,
                        allow_locked_copy=allow_locked,
                    )
                    self.root.after(0, lambda: _on_done(True, manifest, ""))
                except Exception as exc:
                    self.root.after(0, lambda err=str(exc): _on_done(False, None, err))

            def _on_done(ok: bool, manifest: dict | None, err: str):
                export_btn.config(state=tk.NORMAL)
                status_var.set("")
                if not ok or manifest is None:
                    messagebox.showerror("書き出しエラー", f"アカウント書き出しに失敗しました:\n{err}", parent=win)
                    return
                ps_flag = "あり" if manifest.get("has_portable_session") else "なし"
                msg = (
                    f"アカウント「{manifest['account_id']}」の書き出しが完了しました！\n\n"
                    f"保存先: {out_path}\n"
                    f"同梱内容: account_manifest.json + profile/ のみ（Excel/画像は含みません）\n"
                    f"ポータブルセッション: {ps_flag} (Cookie {manifest.get('cookie_count', 0)}件 / "
                    f"localStorage {len(manifest.get('local_storage_origins') or [])}オリジン)\n"
                    f"プロファイルファイル: {manifest.get('profile_files_count', 0)}件 (キャッシュ・ロック除外)\n\n"
                    "別PCやVPSで「📥 アカウント取り込み (.zip)」を選ぶだけで自動再バインド付きで復元されます。"
                )
                self.append_log(
                    f"📤 [書き出し完了] {manifest['account_id']} -> {os.path.basename(out_path)} "
                    f"(account_manifest.json + profile/ のみ, セッション={ps_flag}, Cookie={manifest.get('cookie_count', 0)}件)\n"
                )
                messagebox.showinfo("書き出し完了", msg, parent=win)
                win.destroy()

            threading.Thread(target=_worker, daemon=True).start()

        export_btn = tk.Button(
            btn_f, text="📤 選択アカウントを .zip 書き出し", command=_do_export,
            bg="#0284c7", fg="#ffffff", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=6, cursor="hand2",
        )
        export_btn.pack(side=tk.LEFT)
        tk.Button(
            btn_f, text="閉じる", command=win.destroy,
            bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6, cursor="hand2",
        ).pack(side=tk.RIGHT)

    def import_account_zip_ui(self):
        if not HAS_PORTABILITY:
            messagebox.showerror("エラー", "account_portability.py が見つからないため取り込みできません。")
            return

        zip_path = filedialog.askopenfilename(
            parent=self.root,
            title="取り込むアカウント書き出しファイル (.zip) を選択",
            filetypes=[("ZIP アーカイブ", "*.zip"), ("All files", "*.*")],
        )
        if not zip_path:
            return

        try:
            preview = account_portability.inspect_account_zip(zip_path, self.app_dir)
        except Exception as e:
            messagebox.showerror("ZIP読み込みエラー", f"安全なアカウントZIPとして読み込めませんでした:\n{e}")
            return

        manifest = preview["manifest"]
        cid = preview["clean_id"]

        win = tk.Toplevel(self.root)
        win.title("📥 アカウント取り込み (.zip) プレビュー・確認")
        win.geometry("680x450")
        win.configure(bg="#0f172a")
        win.transient(self.root)
        win.grab_set()

        tk.Label(
            win,
            text=f"アカウント「{manifest.get('account_id', '@' + cid)}」を取り込みますか？",
            fg="#f8fafc", bg="#0f172a", font=("Yu Gothic UI", 11, "bold"), padx=16, pady=12,
        ).pack(anchor="w")

        info_box = tk.Frame(win, bg="#1e293b", padx=14, pady=12, highlightthickness=1, highlightbackground="#334155")
        info_box.pack(fill=tk.X, padx=16, pady=(0, 10))

        ps_str = (
            f"あり (Cookie {manifest.get('cookie_count', 0)}件 / localStorage {len(manifest.get('local_storage_origins') or [])}オリジン)"
            if manifest.get("has_portable_session")
            else "なし"
        )
        rows = [
            ("アカウントID / 表示名", f"{manifest.get('account_id', '')}  /  {manifest.get('name', '')}"),
            ("書き出し日時 / 移行元", f"{manifest.get('exported_at', '-')}  ({manifest.get('source_host', '-')} / {manifest.get('source_platform', '-')})"),
            ("ポータブルセッション", ps_str),
            ("プロファイルフォルダ", f"{manifest.get('profile_dir_name', cid)} ({manifest.get('profile_files_count', 0)} ファイル)"),
            ("取り込み対象", "account_manifest.json + profile/ のみ（既存のExcel・画像ファイルには一切触れません）"),
        ]
        for lbl, val in rows:
            r_fr = tk.Frame(info_box, bg="#1e293b")
            r_fr.pack(fill=tk.X, pady=2)
            tk.Label(r_fr, text=f"{lbl}:", width=22, anchor="w", fg="#94a3b8", bg="#1e293b", font=("Yu Gothic UI", 9, "bold")).pack(side=tk.LEFT)
            tk.Label(r_fr, text=val, anchor="w", fg="#f1f5f9", bg="#1e293b", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT, fill=tk.X, expand=True)

        conflicts = []
        if preview["exists_in_accounts"]:
            conflicts.append("アカウント情報.xlsx（同一ID行あり）")
        if preview["exists_profile"]:
            conflicts.append(f"プロファイル ({preview['existing_profile_name']})")

        conflict_fr = tk.Frame(win, bg="#1e293b", padx=14, pady=10, highlightthickness=1, highlightbackground="#475569")
        conflict_fr.pack(fill=tk.X, padx=16, pady=(0, 10))
        if conflicts:
            tk.Label(
                conflict_fr,
                text="⚠️ 既存プロファイル/アカウント行を上書き更新します: " + " / ".join(conflicts) + "（※投稿Excelは維持）",
                fg="#fbbf24", bg="#1e293b", font=("Yu Gothic UI", 9, "bold"),
            ).pack(anchor="w")
        else:
            tk.Label(
                conflict_fr,
                text="🆕 新規アカウントとして安全に追加されます（他アカウントの行や投稿Excelは維持されます）",
                fg="#34d399", bg="#1e293b", font=("Yu Gothic UI", 9, "bold"),
            ).pack(anchor="w")

        tk.Label(
            win,
            text="🔒 DPAPI対策: 取り込み時に旧PCの暗号化Cookiesとロックファイルを除去し、.portable_needs_rebind を自動配置します。\n"
                 "    次回ブラウザ起動時に新しいPC/VPSのChromeへ portable_session.json から自動再暗号化・ログイン復元します。",
            fg="#38bdf8", bg="#0f172a", font=("Yu Gothic UI", 8), justify="left", padx=16,
        ).pack(anchor="w", pady=(2, 8))

        status_var = tk.StringVar(value="")
        tk.Label(win, textvariable=status_var, fg="#fde68a", bg="#0f172a", font=("Yu Gothic UI", 9), padx=16).pack(anchor="w")

        btn_f = tk.Frame(win, bg="#0f172a", padx=16, pady=10)
        btn_f.pack(fill=tk.X)

        def _do_import():
            existing_prof_dir, _ = account_portability.resolve_profile_dir_existing(self.app_dir, cid)
            if account_portability.is_profile_locked_or_open(self.app_dir, existing_prof_dir, cid):
                if not messagebox.askyesno(
                    "使用中の確認",
                    f"対象アカウント「{cid}」のプロファイルが現在使用中です。\n安全停止・終了してから取り込みを実行しますか？",
                    parent=win,
                ):
                    return
                status_var.set("🔄 使用中のプロファイルを安全停止しています...")
                win.update_idletasks()
                self._close_profile_processes_safely(existing_prof_dir, cid)

            imp_btn.config(state=tk.DISABLED)
            status_var.set("📥 ZIP展開（account_manifest.json + profile/ のみ）を実行中...")

            def _worker():
                try:
                    res = account_portability.import_account_zip(
                        zip_path,
                        self.app_dir,
                        overwrite_mode="profile_only",
                    )
                    self.root.after(0, lambda: _on_done(True, res, ""))
                except Exception as exc:
                    self.root.after(0, lambda err=str(exc): _on_done(False, None, err))

            def _on_done(ok: bool, res: dict | None, err: str):
                imp_btn.config(state=tk.NORMAL)
                status_var.set("")
                if not ok or res is None:
                    messagebox.showerror("取り込みエラー", f"取り込みに失敗しました:\n{err}", parent=win)
                    return

                self.refresh_all_views()
                self.refresh_profiles()
                self.refresh_accounts()
                self.refresh_excel_files()
                self.refresh_theme_account_list()
                self.refresh_image_folders()

                upsert_jp = "既存行を更新" if res["upsert_action"] == "updated" else "末尾へ新規追記"
                summary = (
                    f"アカウント「{res['account_id']}」の取り込みが完了しました！\n\n"
                    f"・対象: account_manifest.json + profile/ のみ\n"
                    f"・アカウント情報.xlsx: {upsert_jp}（他行・追加列・投稿Excelはそのまま維持）\n"
                    f"・プロファイル: {res['profile_dir_name']} ({res['restored_profile_files']}件復元)\n"
                    f"・DPAPI移行準備: 旧Cookies/ロック整理済み / 再バインド予約 (.portable_needs_rebind) = ON\n"
                    f"・ポータブルセッション: {'あり' if res['has_portable_session'] else 'なし'} (Cookie {res['cookie_count']}件)\n\n"
                    "次回ボット起動または「手動Chrome起動」時に自動で新しい環境へログイン再バインドされます。"
                )
                self.append_log(
                    f"📥 [取り込み完了] {res['account_id']} (account_manifest.json + profile/ のみ, "
                    f"アカウント表={upsert_jp}, プロファイル={res['profile_dir_name']}, 再バインド予約=ON)\n"
                )
                messagebox.showinfo("取り込み完了", summary, parent=win)
                win.destroy()

            threading.Thread(target=_worker, daemon=True).start()

        imp_btn = tk.Button(
            btn_f, text="📥 取り込みを実行", command=_do_import,
            bg="#0d9488", fg="#ffffff", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=16, pady=6, cursor="hand2",
        )
        imp_btn.pack(side=tk.LEFT)
        tk.Button(
            btn_f, text="キャンセル", command=win.destroy,
            bg="#334155", fg="#e2e8f0", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6, cursor="hand2",
        ).pack(side=tk.RIGHT)

    # --------------------------------------------------
    # Accounts & Excel Management Methods
    # --------------------------------------------------
    def _find_account_excel_name(self, uid: str) -> str:
        clean = uid.replace("@", "").strip()
        for c in (f"{clean}.xlsx", f"@{clean}.xlsx", f"tweets_{clean}.xlsx"):
            if os.path.exists(os.path.join(self.app_dir, c)):
                return c
        return "(未作成)"

    def refresh_accounts(self):
        if not hasattr(self, "acc_tree"):
            return
        self._dirty_tabs.discard("accounts")
        children = self.acc_tree.get_children()
        if children:
            self.acc_tree.delete(*children)
        if not HAS_OPENPYXL:
            return
        acc_path = os.path.join(self.app_dir, "アカウント情報.xlsx")
        if not os.path.exists(acc_path):
            return
        paused = load_paused_set(self.app_dir)
        suspended = {e["clean_id"] for e in load_suspended_entries(self.app_dir)}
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
                clean_id = sanitize_profile_name(uid).lower()
                state = "🚫除外" if clean_id in suspended else ("⏸休止" if clean_id in paused else "🟢稼働")
                masked_pw = "●" * min(len(pw), 8) if pw else ""
                ex_name = self._find_account_excel_name(uid)
                self.acc_tree.insert("", tk.END, values=(uid, masked_pw, nm, tok[:18] + ("..." if len(tok) > 18 else ""), state, ex_name), tags=(str(r_idx),))
        except Exception as e:
            self.append_log(f"⚠️ アカウント情報.xlsx 読込エラー: {e}\n")
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

    def on_select_account(self, _event=None):
        sel = self.acc_tree.selection()
        if not sel or not HAS_OPENPYXL:
            return
        vals = self.acc_tree.item(sel[0], "values")
        if not vals:
            return
        uid = vals[0]
        self.acc_id_var.set(uid)
        self.profile_name_var.set(uid.lstrip("@"))
        acc_path = os.path.join(self.app_dir, "アカウント情報.xlsx")
        wb = None
        try:
            wb = openpyxl.load_workbook(acc_path, data_only=True, read_only=True)
            ws = wb["アカウント情報"] if "アカウント情報" in wb.sheetnames else wb.active
            for row in ws.iter_rows(min_row=2, max_col=4, values_only=True):
                c_uid = str(row[0] or "").strip() if len(row) > 0 else ""
                if c_uid == uid:
                    self.acc_pw_var.set(str(row[1] or "").strip() if len(row) > 1 else "")
                    self.acc_name_var.set(str(row[2] or "").strip() if len(row) > 2 else "")
                    self.acc_tok_var.set(str(row[3] or "").strip() if len(row) > 3 else "")
                    break
        except Exception:
            pass
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

    def save_account_row(self):
        if not HAS_OPENPYXL:
            messagebox.showerror("エラー", "openpyxl が読み込めないため編集できません。")
            return
        uid = self.acc_id_var.get().strip()
        if not uid:
            messagebox.showwarning("入力確認", "アカウントIDを入力してください。")
            return
        pw = self.acc_pw_var.get().strip()
        nm = self.acc_name_var.get().strip() or uid
        tok = self.acc_tok_var.get().strip()

        acc_path = os.path.join(self.app_dir, "アカウント情報.xlsx")
        try:
            if os.path.exists(acc_path):
                wb = openpyxl.load_workbook(acc_path)
                ws = wb["アカウント情報"] if "アカウント情報" in wb.sheetnames else wb.active
            else:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "アカウント情報"
                for idx, h in enumerate(["アカウントID", "アカウントpw", "アカウント名", "auth_token"], 1):
                    ws.cell(1, idx, h)

            target_row = None
            for r in range(2, ws.max_row + 1):
                if str(ws.cell(r, 1).value or "").strip() == uid:
                    target_row = r
                    break
            if target_row is None:
                target_row = max(2, ws.max_row + 1)
                while target_row > 2 and not any(ws.cell(target_row - 1, c).value for c in range(1, 5)):
                    target_row -= 1

            ws.cell(target_row, 1, uid)
            ws.cell(target_row, 2, pw)
            ws.cell(target_row, 3, nm)
            ws.cell(target_row, 4, tok)
            wb.save(acc_path)
            self.refresh_accounts()
            self.refresh_dashboard()
            messagebox.showinfo("保存完了", f"アカウント「{uid}」を アカウント情報.xlsx に保存しました。")
        except PermissionError:
            messagebox.showerror("保存エラー", "アカウント情報.xlsx が Excel で開かれているため保存できません。Excel を閉じて再実行してください。")
        except Exception as e:
            messagebox.showerror("保存エラー", str(e))

    def delete_account_row(self):
        if not HAS_OPENPYXL:
            return
        uid = self.acc_id_var.get().strip()
        if not uid:
            messagebox.showinfo("選択", "削除するアカウントを選択してください。")
            return
        if not messagebox.askyesno("削除確認", f"アカウント情報.xlsx から「{uid}」を削除しますか？"):
            return
        acc_path = os.path.join(self.app_dir, "アカウント情報.xlsx")
        try:
            wb = openpyxl.load_workbook(acc_path)
            ws = wb["アカウント情報"] if "アカウント情報" in wb.sheetnames else wb.active
            for r in range(2, ws.max_row + 1):
                if str(ws.cell(r, 1).value or "").strip() == uid:
                    ws.delete_rows(r)
                    wb.save(acc_path)
                    break
            self.refresh_accounts()
            self.refresh_dashboard()
        except PermissionError:
            messagebox.showerror("削除エラー", "アカウント情報.xlsx を閉じてから実行してください。")
        except Exception as e:
            messagebox.showerror("削除エラー", str(e))

    def refresh_excel_files(self):
        if not hasattr(self, "excel_listbox"):
            return
        self.excel_listbox.delete(0, tk.END)
        for path in sorted(glob.glob(os.path.join(self.app_dir, "*.xlsx"))):
            fname = os.path.basename(path)
            if fname.startswith("~$"):
                continue
            self.excel_listbox.insert(tk.END, fname)

    def open_selected_excel(self):
        sel = self.excel_listbox.curselection()
        if not sel:
            messagebox.showinfo("選択", "開くExcelファイルを一覧から選択してください。")
            return
        fname = self.excel_listbox.get(sel[0])
        self.open_path(os.path.join(self.app_dir, fname))

    def run_excel_theme_updater(self):
        updater = os.path.join(self.app_dir, "update_themes_excel.py")
        if not os.path.isfile(updater):
            messagebox.showerror("エラー", "update_themes_excel.py が見つかりません。")
            return
        try:
            res = subprocess.run(
                [find_python_cli(), updater],
                cwd=self.app_dir,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            self.refresh_excel_files()
            self.refresh_theme_account_list()
            self.refresh_dashboard()
            out = (res.stdout or "") + (res.stderr or "")
            messagebox.showinfo("Excel最適化完了", out.strip() or "全Excelファイルのテーマ別カラー書式を更新しました。")
        except Exception as e:
            messagebox.showerror("実行エラー", str(e))

    def open_path(self, path: str):
        if not os.path.exists(path):
            messagebox.showwarning("見つかりません", f"対象が存在しません:\n{path}")
            return
        try:
            if sys.platform == "win32":
                os.startfile(path)
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("エラー", str(e))

    def _perform_full_exit_cleanup(self):
        if self._exit_cleaned:
            return
        self._exit_cleaned = True
        self._closing.set()
        request_graceful_stop(self.app_dir)

        if self.bot_proc is not None and self.bot_proc.poll() is None:
            try:
                self.bot_proc.wait(timeout=1.5)
            except Exception:
                try:
                    _kill_pid_tree(self.bot_proc.pid)
                except Exception:
                    pass
                if self.bot_proc.poll() is None:
                    try:
                        self.bot_proc.terminate()
                        self.bot_proc.wait(timeout=1.5)
                    except Exception:
                        try:
                            self.bot_proc.kill()
                        except Exception:
                            pass

        kill_external_bots_on_windows()
        close_all_session_browsers(self.app_dir, self.sessions_root, self._spawned_chrome_procs)

        for fp in ("stop_bot.flag", "bot_running.pid", "bot_active_profile.txt"):
            p = os.path.join(self.app_dir, fp)
            try:
                if os.path.exists(p):
                    os.remove(p)
            except Exception:
                pass

    def _atexit_cleanup(self):
        try:
            self._perform_full_exit_cleanup()
        except Exception:
            pass

    def on_close(self):
        bot_alive = (self.bot_proc is not None and self.bot_proc.poll() is None) or check_any_bot_running_fast(self.app_dir)
        if bot_alive:
            ans = messagebox.askyesno(
                "終了確認",
                "自動投稿ボットが稼働中です。\nボットと開いているAI専用・アカウント用ウィンドウをすべて閉じて終了しますか？",
            )
            if not ans:
                return

        try:
            self.root.withdraw()
            self.root.update_idletasks()
        except Exception:
            pass

        self._perform_full_exit_cleanup()

        try:
            self.root.destroy()
        except Exception:
            pass


def main():
    root = tk.Tk()
    XBotControlPanel(root)
    root.mainloop()


if __name__ == "__main__":
    main()
