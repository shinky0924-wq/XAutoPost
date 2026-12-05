#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
====================================================================
X (Twitter) ブラウザ自動操縦・自動ツイートボット (テーマ別管理・完全統合版)
====================================================================
【統合機能一覧】
  1. 【テーマ別マルチシート管理】
     - Excelの下部シート（タブ）ごとに独立した「テーマ」として運用
     - 各シート1〜2行目に「実行時間 / 曜日 / ポスト間隔 / 投稿モード / 有効/無効」を設定
  2. 【ポスト別 投稿時間フィルタ＆即スキップ】
     - 各ポストの「投稿時間」列（7～10, ７～１０, 7時から10時, 22～2, 7～10, 18～21 等）を判定
     - 時間外のポストはステータスを変更せず即スキップして次のポストへ進む
     - 空白のポストは通常通りテーマの実行時間・曜日に従って稼働
  3. 【1窓・順番交代ローテーション & メディア通信ブロック】
     - 常に開くブラウザは1つのみ ＆ アップロード通信を保護しつつ画像・動画読込を遮断
  4. 【スピンタックス＆動的タグ置換】
     - {A|B|C} ＆ {日付}{月日}{曜日}{時間}{時刻}{午前午後}
  5. 【案3: 画像クールダウン＆アカウント間重複防止】
     - 同一アカウント：30日間再選出禁止 (image_history.json)
     - 他アカウント：7日間共有禁止（同一IP重複対策）
  6. 【凍結アカウント即時永久除外】
     - 凍結・制限検知時にメモリ＆アカウント情報Excelから即座に除外し再起動不要で継続
  7. 【chrome_launcher.exe 連携 & 括弧付きフォルダ対応】
     - browser_sessions/ の手動ログイン済みプロファイルを自動引き継ぎ
     - X_BOT_配布用(Python不要) 等でも Playwright ドライバを正常起動
====================================================================
"""

import os
import sys
import re
import time
import glob
import json
import shutil
import socket
import random
import weakref
import logging
import asyncio
import tempfile
import traceback
import subprocess
import unicodedata
import urllib.request
import openpyxl
from openpyxl.styles import Font, PatternFill
from datetime import datetime, timedelta, time as dt_time
from playwright.sync_api import sync_playwright

try:
    import ai_post_engine
    HAS_AI_ENGINE = True
except Exception:
    ai_post_engine = None
    HAS_AI_ENGINE = False

try:
    import account_portability
    HAS_PORTABILITY = True
except Exception:
    account_portability = None
    HAS_PORTABILITY = False

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

def get_app_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def sanitize_filename_part(name: str) -> str:
    cleaned = str(name or "").replace("@", "").strip()
    cleaned = re.sub(r'[<>:"/\\|?*]', "_", cleaned)
    return cleaned or "unknown"


def get_log_dir() -> str:
    d = os.path.join(get_app_dir(), "log")
    os.makedirs(d, exist_ok=True)
    return d


def get_screenshot_dir(account_name: str | None = None) -> str:
    base = os.path.join(get_app_dir(), "screenshots")
    if account_name:
        target = os.path.join(base, sanitize_filename_part(account_name))
    else:
        target = base
    os.makedirs(target, exist_ok=True)
    return target


_LOG_FORMATTER = logging.Formatter('[%(asctime)s] [%(levelname)s] [XBrowserBot] %(message)s')
_CURRENT_FILE_HANDLER: logging.FileHandler | None = None
_CURRENT_LOG_PATH: str | None = None

logging.basicConfig(
    level=logging.INFO,
    format='[%(asctime)s] [%(levelname)s] [XBrowserBot] %(message)s',
    handlers=[logging.StreamHandler(sys.stdout)],
)
logger = logging.getLogger("XBrowserBot")


def switch_account_log(account_name: str | None = None):
    """出力先ファイルを log/<アカウント名>.log（待機・システム時は log/system.log）へ切り替える"""
    global _CURRENT_FILE_HANDLER, _CURRENT_LOG_PATH
    try:
        filename = f"{sanitize_filename_part(account_name)}.log" if account_name else "system.log"
        target_path = os.path.abspath(os.path.join(get_log_dir(), filename))
        if _CURRENT_LOG_PATH == target_path and _CURRENT_FILE_HANDLER is not None:
            return

        root_logger = logging.getLogger()
        if _CURRENT_FILE_HANDLER is not None:
            try:
                _CURRENT_FILE_HANDLER.flush()
                _CURRENT_FILE_HANDLER.close()
            except Exception:
                pass
            try:
                root_logger.removeHandler(_CURRENT_FILE_HANDLER)
            except Exception:
                pass
            _CURRENT_FILE_HANDLER = None

        fh = logging.FileHandler(target_path, encoding="utf-8")
        fh.setLevel(logging.INFO)
        fh.setFormatter(_LOG_FORMATTER)
        root_logger.addHandler(fh)
        _CURRENT_FILE_HANDLER = fh
        _CURRENT_LOG_PATH = target_path
    except Exception:
        pass


def close_account_log():
    global _CURRENT_FILE_HANDLER, _CURRENT_LOG_PATH
    root_logger = logging.getLogger()
    if _CURRENT_FILE_HANDLER is not None:
        try:
            _CURRENT_FILE_HANDLER.flush()
            _CURRENT_FILE_HANDLER.close()
        except Exception:
            pass
        try:
            root_logger.removeHandler(_CURRENT_FILE_HANDLER)
        except Exception:
            pass
        _CURRENT_FILE_HANDLER = None
        _CURRENT_LOG_PATH = None


def save_account_screenshot(page, account_name: str = "", label: str = "capture", max_keep: int = 100) -> str | None:
    """アカウント別フォルダ screenshots/<アカウント名>/ にスクショを保存"""
    if page is None:
        return None
    try:
        safe_acc = sanitize_filename_part(account_name or "system")
        safe_lbl = sanitize_filename_part(label or "capture")
        out_dir = get_screenshot_dir(safe_acc)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
        filename = f"{ts}_{safe_lbl}.png"
        out_path = os.path.join(out_dir, filename)
        page.screenshot(path=out_path, timeout=10000)
        logger.info(f"📸 スクショ保存: screenshots/{safe_acc}/{filename}")

        if max_keep > 0:
            try:
                files = sorted(glob.glob(os.path.join(out_dir, "*.png")), key=os.path.getmtime)
                for old_file in files[:-max_keep]:
                    try:
                        os.remove(old_file)
                    except Exception:
                        pass
            except Exception:
                pass
        return out_path
    except Exception as e:
        logger.debug(f"スクショ保存スキップ: {e}")
        return None


switch_account_log(None)

LEGACY_IGNORED_SHEETS = {"設定", "日常ツイート", "自動削除設定", "アカウント設定", "AI出力NG語句"}
AUTO_DELETE_QUEUE_FILE = "auto_delete_queue.json"
def normalize_text(val) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%H:%M")
    if isinstance(val, dt_time):
        return val.strftime("%H:%M")
    return unicodedata.normalize("NFKC", str(val)).strip()


# ==========================================
# 凍結アカウントの即時永久除外メモリセット（再起動不要）
# ==========================================
BLACKLISTED_ACCOUNTS = set()
SUSPENDED_FILE = "suspended_accounts.txt"


def load_blacklist():
    global BLACKLISTED_ACCOUNTS
    if os.path.exists(SUSPENDED_FILE):
        try:
            with open(SUSPENDED_FILE, "r", encoding="utf-8") as f:
                for line in f:
                    acc = line.split(",")[0].strip().replace("@", "").lower()
                    if acc:
                        BLACKLISTED_ACCOUNTS.add(acc)
            logger.info(f"🚫 登録済みブラックリスト: {len(BLACKLISTED_ACCOUNTS)} 件のアカウントを読み込みました")
        except Exception:
            pass


load_blacklist()

# ==========================================
# 【案3】画像クールダウン＆アカウント間重複防止ロック
# ==========================================
IMAGE_HISTORY_FILE = "image_history.json"
IMAGE_COOLDOWN_SAME_ACCOUNT_DAYS = 30  # 同一アカウント：30日間再選出禁止
IMAGE_COOLDOWN_CROSS_ACCOUNT_DAYS = 7  # 他アカウント：7日間共有禁止


def load_image_history():
    if os.path.exists(IMAGE_HISTORY_FILE):
        try:
            with open(IMAGE_HISTORY_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_image_history(history):
    try:
        with open(IMAGE_HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump(history, f, ensure_ascii=False, indent=2)
    except Exception as e:
        logger.warning(f"画像履歴保存エラー: {e}")


def record_image_usage(image_path, handle):
    if not image_path:
        return
    history = load_image_history()
    img_name = os.path.basename(image_path)
    clean_handle = handle.replace("@", "").lower()
    if img_name not in history:
        history[img_name] = []
    history[img_name].append({
        "account": clean_handle,
        "used_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    })
    save_image_history(history)
    logger.info(f"📸 [画像履歴更新] [{handle}] が「{img_name}」の使用を記録しました。")


def is_image_available(img_name, current_handle, history):
    clean_handle = current_handle.replace("@", "").lower()
    records = history.get(img_name, [])
    now = datetime.now()
    for rec in records:
        try:
            dt = datetime.strptime(rec["used_at"], "%Y-%m-%d %H:%M:%S")
            diff_days = (now - dt).total_seconds() / 86400.0
            rec_acc = rec.get("account", "").lower()
            if rec_acc == clean_handle and diff_days < IMAGE_COOLDOWN_SAME_ACCOUNT_DAYS:
                return False, f"同一アカウント利用から{int(diff_days)}日（30日待機中）"
            if rec_acc != clean_handle and diff_days < IMAGE_COOLDOWN_CROSS_ACCOUNT_DAYS:
                return False, f"他アカウント(@{rec_acc})利用から{int(diff_days)}日（7日待機中）"
        except Exception:
            pass
    return True, "OK"


def resolve_random_image_from_folder(raw_target, handle=""):
    target_path = str(raw_target or "").strip().replace('"', '').replace("'", "")
    if not target_path or target_path in ["(なし)", "なし", "none", "None"]:
        return None

    app_dir = get_app_dir()
    search_dirs = [
        target_path,
        os.path.join("images", target_path),
        os.path.join(app_dir, target_path),
        os.path.join(app_dir, "images", target_path),
    ]

    if os.path.isfile(target_path):
        return os.path.abspath(target_path)

    valid_folder = None
    for d in search_dirs:
        if d and os.path.isdir(d):
            valid_folder = os.path.abspath(d)
            break

    if not valid_folder:
        return None

    img_exts = ("*.jpg", "*.jpeg", "*.png", "*.webp", "*.gif")
    candidates = []
    for ext in img_exts:
        candidates.extend(glob.glob(os.path.join(valid_folder, ext)))
        candidates.extend(glob.glob(os.path.join(valid_folder, ext.upper())))

    if not candidates:
        return None

    candidates = list(set(candidates))
    history = load_image_history()

    available_files = []
    for fpath in candidates:
        fname = os.path.basename(fpath)
        ok, _ = is_image_available(fname, handle, history)
        if ok:
            available_files.append(fpath)

    if available_files:
        chosen = random.choice(available_files)
        logger.info(
            f"📸 画像フォルダ [{os.path.basename(valid_folder)}] から選出"
            f"（クールダウン合格: {os.path.basename(chosen)} / 候補数: {len(available_files)}/{len(candidates)}）"
        )
        return os.path.abspath(chosen)

    logger.warning(f"⚠️ [{os.path.basename(valid_folder)}] の全画像がクールダウン待機中です。最も過去に使用された画像を安全に再利用します。")

    def get_last_used_dt(fpath):
        fname = os.path.basename(fpath)
        records = history.get(fname, [])
        if not records:
            return datetime.min
        try:
            return max(datetime.strptime(r["used_at"], "%Y-%m-%d %H:%M:%S") for r in records)
        except Exception:
            return datetime.min

    oldest_file = min(candidates, key=get_last_used_dt)
    return os.path.abspath(oldest_file)


# ==========================================
# スピンタックス & 動的タグ置換
# ==========================================
def expand_spintax(text: str) -> str:
    pattern = re.compile(r'\{([^{}]+)\}')
    while True:
        match = pattern.search(text)
        if not match:
            break
        choices = match.group(1).split('|')
        chosen = random.choice(choices)
        text = text[:match.start()] + chosen + text[match.end():]
    return text


def replace_dynamic_tags(text: str) -> str:
    now = datetime.now()
    weekdays_jp = ["月", "火", "水", "木", "金", "土", "日"]
    weekday_str = weekdays_jp[now.weekday()]

    text = text.replace("{日付}", now.strftime("%Y年%m月%d日"))
    text = text.replace("{月日}", f"{now.month}月{now.day}日")
    text = text.replace("{曜日}", weekday_str)
    text = text.replace("{時間}", now.strftime("%H:%M"))
    text = text.replace("{時刻}", now.strftime("%H:%M"))
    text = text.replace("{午前午後}", "午前" if now.hour < 12 else "午後")
    return text


# ==========================================
# 時間帯・曜日・間隔パーサー（全角・日本語・複数範囲・日またぎ対応）
# ==========================================
def parse_single_time_to_minutes(token: str) -> int | None:
    """
    単一時刻文字列（例: "7", "07:00", "7時", "7時半", "7時30分", "22:00", "24:00"）を分(0..1440)へ変換
    """
    s = normalize_text(token)
    if not s:
        return None
    s = re.sub(r'\s+', '', s)
    # 先頭の不要な修飾語（例: 翌, 午前）を取り除く補助（ただし午後対応）
    is_pm = False
    if "午後" in s or "pm" in s.lower():
        is_pm = True
    s_clean = re.sub(r'(翌|午前|午後|am|pm)', '', s, flags=re.IGNORECASE)

    # パターン1: HH:MM または HH時MM分 / HH時半 / HH時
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
    """
    柔軟な投稿時間・実行時間判定:
      - 空白 / None / "0:00-0:00" / "24時間" -> True（常に投稿可能）
      - "7～10", "７～１０", "7〜10", "7-10", "7時から10時", "7時～10時", "7:00-10:00"
        -> 7:00 <= 現在時刻 <= 10:00 の間 True（6:59 や 10:01 は False）
      - 日またぎ: "22～2" -> 22:00〜翌2:00 (現在 >= 22:00 または 現在 <= 2:00)
      - 複数時間帯: "7～10, 18～21"（カンマ・読点区切り）-> いずれかに一致で True
    """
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
        # 区切り文字を "~" に統一（"から", "〜", "～", "−", "–", "—", "ー", "-", "to"）
        unified = re.sub(r'(?:から|〜|～|~|−|–|—|ー|-|\bto\b)', '~', seg, flags=re.IGNORECASE)
        parts = [p.strip() for p in unified.split('~') if p.strip()]
        if len(parts) < 2:
            # 単一時刻のみ書かれている場合（例: "8時" -> 8:00〜8:59相当ではなく一致判定、解釈不能なら次へ）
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
        # 0:00-0:00 は24時間稼働扱い
        if s_min == 0 and e_min == 0:
            return True

        if s_min <= e_min:
            # 通常帯（例: 7:00〜10:00 は 7:00〜10:00 ちょうどまで対象、10:01から対象外）
            if s_min <= cur_min <= e_min:
                return True
        else:
            # 日またぎ（例: 22:00〜翌2:00）
            if cur_min >= s_min or cur_min <= e_min:
                return True

    # 有効な書式が1つも解釈できない入力だった場合は安全のためブロックせずFalseにはしない？
    # いや、誤記でも意図せず発火しないよう valid_range_found なら False、未記載扱いなら True
    return False if valid_range_found else True


def is_today_allowed(weekday_spec, now_dt: datetime | None = None) -> bool:
    """
    曜日設定を判定:
      - 空白 / 毎日 / 全日 / * / all -> True
      - 平日 / 月～金 / 月-金 -> 月〜金 True
      - 土日 / 週末 -> 土日 True
      - 月水金 / 月,火,木 など -> 該当曜日のみ True
    """
    raw = normalize_text(weekday_spec)
    if not raw or raw.lower() in ("毎日", "全日", "すべて", "all", "*", "none", "nan"):
        return True

    if now_dt is None:
        now_dt = datetime.now()
    wd = now_dt.weekday()  # 0=月 .. 6=日

    if "平日" in raw or "月~金" in raw or "月-金" in raw or "月〜金" in raw:
        return wd < 5
    if "土日" in raw or "週末" in raw:
        return wd >= 5

    jp_days = ["月", "火", "水", "木", "金", "土", "日"]
    en_days = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"]

    matched_any_token = False
    for ch in jp_days:
        if ch in raw:
            matched_any_token = True
    low = raw.lower()
    for ed in en_days:
        if ed in low:
            matched_any_token = True

    if not matched_any_token:
        return True

    return (jp_days[wd] in raw) or (en_days[wd] in low)


def parse_interval_seconds(interval_spec) -> tuple[int, int]:
    """
    ポスト間隔（例: "120~360分", "60-120", "30秒", "1~2時間"）を (min_sec, max_sec) に変換
    """
    default_min, default_max = 120 * 60, 360 * 60
    raw = normalize_text(interval_spec)
    if not raw:
        return default_min, default_max

    unit_mult = 60
    if "秒" in raw or raw.lower().endswith("s") or "sec" in raw.lower():
        unit_mult = 1
    elif "時間" in raw or "hour" in raw.lower() or raw.lower().endswith("h"):
        unit_mult = 3600

    nums = re.findall(r'\d+(?:\.\d+)?', raw)
    if not nums:
        return default_min, default_max

    try:
        v1 = max(1, int(float(nums[0]) * unit_mult))
        v2 = max(v1, int(float(nums[1]) * unit_mult)) if len(nums) >= 2 else v1
        return min(v1, v2), max(v1, v2)
    except Exception:
        return default_min, default_max


def parse_post_mode(mode_spec) -> int:
    """0: 上から順 / 1: ランダム"""
    raw = normalize_text(mode_spec)
    if not raw:
        return 1
    if raw.startswith("0") or ("上" in raw and "ランダム" not in raw) or ("順" in raw and "ランダム" not in raw):
        return 0
    return 1


def parse_theme_active(active_spec) -> bool:
    raw = normalize_text(active_spec).lower()
    if not raw:
        return True
    if raw in ("無効", "停止", "off", "false", "0", "disable", "disabled", "×", "✕"):
        return False
    return True


ALL_EMOJIS = [
    "😀", "😃", "😄", "😁", "😆", "😅", "😂", "🤣", "😊", "😇", "🙂", "🙃", "😉", "😌", "😍", "🥰",
    "👍", "👏", "🙌", "👐", "🤲", "🤝", "🙏", "✌️", "🤞", "🤟", "🤘", "👌", "👈", "👉",
    "✨", "🌟", "⭐", "💫", "⚡", "💥", "🔥", "🌈", "☀️", "🌤️", "⛅", "🌥️", "☁️", "🌦️", "🌧️",
    "🎉", "🎊", "🎈", "🎁", "🎀", "🪄", "🎯", "🏆", "🥇", "🥈", "🥉", "🏅", "🎖️", "🎪", "🎨"
]
ALL_EMOJIS = list(dict.fromkeys(ALL_EMOJIS))
LAST_USED_EMOJI = None


def get_unique_random_emoji():
    global LAST_USED_EMOJI
    candidates = [e for e in ALL_EMOJIS if e != LAST_USED_EMOJI]
    chosen = random.choice(candidates)
    LAST_USED_EMOJI = chosen
    return chosen


def human_mouse_move(page, target_x=None, target_y=None):
    try:
        if target_x is None or target_y is None:
            target_x = random.randint(300, 800)
            target_y = random.randint(200, 600)
        page.mouse.move(target_x, target_y, steps=2)
    except Exception:
        pass


def human_typing(page, text):
    """React/Draft.js エディタへコピペではなく人間がキーボードで入力するように1文字ずつ自然な揺らぎで打ち込む"""
    if not text:
        return
    clean_text = str(text).replace("\r\n", "\n").replace("\r", "\n")
    total_len = len(clean_text)
    # 長文でもタイムアウトしない範囲で、人間らしいタイピング速度に調整
    if total_len <= 100:
        min_gap, max_gap = 0.045, 0.095
    elif total_len <= 180:
        min_gap, max_gap = 0.032, 0.072
    else:
        min_gap, max_gap = 0.022, 0.052

    for ch in clean_text:
        if is_stop_requested():
            return
        if ch == "\n":
            time.sleep(random.uniform(0.10, 0.24))
            try:
                page.keyboard.press("Enter")
            except Exception:
                pass
            time.sleep(random.uniform(0.16, 0.38))
            continue

        # サロゲートペア領域の絵文字等のみ1文字単位でinsert_text、それ以外はkeystrokeイベントで打鍵
        if ord(ch) > 0xFFFF:
            time.sleep(random.uniform(0.06, 0.16))
            try:
                page.keyboard.insert_text(ch)
            except Exception:
                pass
            time.sleep(random.uniform(0.05, 0.14))
            continue

        hold_ms = random.randint(15, 42)
        try:
            page.keyboard.type(ch, delay=hold_ms)
        except Exception:
            try:
                page.keyboard.insert_text(ch)
            except Exception:
                pass

        gap = random.uniform(min_gap, max_gap)
        if ch in "。！？.!?":
            gap += random.uniform(0.12, 0.30)
        elif ch in "、,・…：:":
            gap += random.uniform(0.05, 0.14)
        elif ch == " " or ch == "　":
            gap += random.uniform(0.02, 0.08)
        elif random.random() < 0.045:
            # たまに指を止めて考えるような自然な間
            gap += random.uniform(0.08, 0.22)
        time.sleep(gap)

    time.sleep(random.uniform(0.20, 0.45))


def resolve_image_path(raw_path, handle=""):
    if not raw_path:
        return None
    clean = str(raw_path).replace('"', '').replace("'", "").strip()
    if not clean or clean in ["(なし)", "なし", "none", "None"]:
        return None
    if os.path.isdir(clean) or os.path.isdir(os.path.join("images", clean)):
        return resolve_random_image_from_folder(clean, handle=handle)
    if os.path.exists(clean):
        return os.path.abspath(clean)
    fname = os.path.basename(clean)
    candidate_dirs = [
        "images",
        os.path.join(get_app_dir(), "images"),
        os.path.abspath("images"),
        os.path.abspath(os.path.join("..", "images"))
    ]
    for cdir in candidate_dirs:
        test_path = os.path.join(cdir, fname)
        if os.path.exists(test_path):
            return os.path.abspath(test_path)
    return None


def find_excel_for_account(user_id):
    clean_id = user_id.replace("@", "").strip()
    candidates = [f"{clean_id}.xlsx", f"@{clean_id}.xlsx", f"tweets_{clean_id}.xlsx"]
    for c in candidates:
        if os.path.exists(c):
            return c
    return None


PAUSED_ACCOUNTS_FILE = "paused_accounts.json"


def load_paused_accounts() -> set[str]:
    p = os.path.join(get_app_dir(), PAUSED_ACCOUNTS_FILE)
    if not os.path.exists(p):
        return set()
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            return {str(x).replace("@", "").strip().lower() for x in data if str(x).strip()}
    except Exception:
        pass
    return set()


def load_accounts(include_paused: bool = False):
    accounts_file = os.path.join(get_app_dir(), "アカウント情報.xlsx")
    if not os.path.exists(accounts_file):
        accounts_file = "アカウント情報.xlsx"
    accounts = []
    if not os.path.exists(accounts_file):
        return accounts
    paused_set = set() if include_paused else load_paused_accounts()
    try:
        wb = openpyxl.load_workbook(accounts_file, data_only=True)
        ws = wb["アカウント情報"] if "アカウント情報" in wb.sheetnames else wb.active
        for row in range(2, ws.max_row + 1):
            user_id = str(ws.cell(row, 1).value or "").strip()
            pw = str(ws.cell(row, 2).value or "").strip()
            name = str(ws.cell(row, 3).value or "").strip()
            token = str(ws.cell(row, 4).value or "").strip()
            if not user_id:
                continue
            clean_id = user_id.replace("@", "").lower()

            if clean_id in BLACKLISTED_ACCOUNTS:
                continue
            if not include_paused and clean_id in paused_set:
                continue

            handle = user_id if user_id.startswith("@") else "@" + user_id
            excel_file = find_excel_for_account(user_id)
            accounts.append({
                "handle": handle,
                "user_id": user_id,
                "clean_id": clean_id,
                "name": name or handle,
                "password": pw,
                "auth_token": token,
                "excel_path": excel_file
            })
    except Exception as e:
        logger.error(f"アカウント情報読み込みエラー: {e}")
    return accounts


def blacklist_and_remove_account(target_handle, reason="凍結・制限検知"):
    global BLACKLISTED_ACCOUNTS
    clean_target = target_handle.replace("@", "").strip().lower()

    BLACKLISTED_ACCOUNTS.add(clean_target)
    logger.critical(f"🚫【即時除外】[{target_handle}] をメモリ上の永久ブロックリストに追加しました（アプリ再起動不要）")

    try:
        with open(SUSPENDED_FILE, "a", encoding="utf-8") as f:
            f.write(f"{target_handle},{datetime.now().strftime('%Y-%m-%d %H:%M:%S')},{reason}\n")
    except Exception:
        pass

    accounts_file = "アカウント情報.xlsx"
    if os.path.exists(accounts_file):
        for attempt in range(3):
            try:
                wb = openpyxl.load_workbook(accounts_file)
                ws = wb["アカウント情報"] if "アカウント情報" in wb.sheetnames else wb.active
                row_to_delete = None
                for r in range(2, ws.max_row + 1):
                    val = str(ws.cell(r, 1).value or "").strip().replace("@", "").lower()
                    if val == clean_target:
                        row_to_delete = r
                        break
                if row_to_delete:
                    ws.delete_rows(row_to_delete)
                    wb.save(accounts_file)
                    logger.info(f"🗑️「アカウント情報.xlsx」から [{target_handle}] の行を削除しました。")
                break
            except PermissionError:
                time.sleep(2)
            except Exception as e:
                logger.error(f"Excel削除エラー: {e}")
                break


def check_suspension_or_lock(page):
    suspension_keywords = [
        "アカウントが凍結されています", "アカウントは凍結されています", "アカウントがロックされています",
        "ご利用のアカウントは現在制限されています", "アカウントは一時的に制限されています",
        "Your account has been suspended", "Account suspended", "Your account is locked",
        "account is temporarily restricted", "アカウントへのアクセスが制限されています"
    ]
    try:
        content = page.content()
        for kw in suspension_keywords:
            if kw in content:
                return kw
    except Exception:
        pass
    return None


# ==========================================
# テーマ別マルチシート読み込み＆ステータス更新
# ==========================================
def _parse_active_flag_bool(val, default: bool = True) -> bool:
    raw = normalize_text(val).lower()
    if not raw:
        return default
    if raw in ("無効", "停止", "off", "false", "0", "disable", "disabled", "×", "✕", "no"):
        return False
    if raw in ("有効", "稼働", "on", "true", "1", "enable", "enabled", "○", "◯", "yes"):
        return True
    return default


def _parse_single_duration_seconds(token: str, default_unit: str = "分") -> int:
    t = normalize_text(token).lower()
    if not t:
        return 0
    m = re.search(r"(\d+(?:\.\d+)?)", t)
    if not m:
        return 0
    num = float(m.group(1))
    if "秒" in t or re.search(r"(?:s|sec|secs|second|seconds)\b", t):
        mult = 1
    elif "時" in t or re.search(r"(?:h|hr|hrs|hour|hours)\b", t):
        mult = 3600
    elif "分" in t or re.search(r"(?:m|min|mins|minute|minutes)\b", t):
        mult = 60
    else:
        mult = 1 if default_unit == "秒" else (3600 if default_unit == "時間" else 60)
    return max(0, int(round(num * mult)))


def parse_skip_wait_seconds(wait_spec) -> tuple[int, int]:
    """スキップ時待機時間（例: 0, "0.5", "10~30分", "5分", "30秒"）を (min_sec, max_sec) に変換（0秒待機対応）"""
    if isinstance(wait_spec, (int, float)):
        sec = max(0, int(round(float(wait_spec) * 60)))
        return sec, sec
    raw = normalize_text(wait_spec)
    if not raw:
        return 0, 0
    if re.fullmatch(r"\d+(?:\.\d+)?", raw):
        sec = max(0, int(round(float(raw) * 60)))
        return sec, sec
    parts = re.split(r"\s*[~〜～\-]\s*", raw)
    if len(parts) >= 2:
        low_tail = parts[1].lower()
        def_unit = "秒" if "秒" in low_tail else ("時間" if "時" in low_tail else "分")
        s1 = _parse_single_duration_seconds(parts[0], default_unit=def_unit)
        s2 = _parse_single_duration_seconds(parts[1], default_unit=def_unit)
        return min(s1, s2), max(s1, s2)
    s = _parse_single_duration_seconds(raw, default_unit="分")
    return s, s


DEFAULT_AI_NG_WORDS_LIST = [
    "この投稿者に向けて",
    "作成することはできません",
    "できかねます",
    "成人確認を徹底し",
    "法令順守について事実だけを明示",
    "お答えできません",
    "控えさせていただきます",
    "ポリシーに反する",
    "ガイドラインに違反",
    "I cannot create",
    "I'm sorry, but",
]


def load_account_runtime_settings(excel_path: str) -> tuple[dict, bool]:
    """
    「アカウント設定」シートを読み込む。
    戻り値: (settings_dict, has_sheet_bool)
    """
    defaults = {
        "show_browser": 1,
        "concurrent_guard": 1,
        "stealth_env": 1,
        "startup_warmup": 1,
        "idle_warmup": 1,
        "ai_same_retry_enabled": 1,
        "ai_same_retry_count": 3,
        "ai_skip_wait_min": 0.0,
        "ai_skip_wait_max": 0.0,
        "ai_skip_db_enabled": 0,
        "ai_ng_check_enabled": 1,
    }
    if not excel_path or not os.path.exists(excel_path):
        return defaults, False
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        if "アカウント設定" not in wb.sheetnames:
            return defaults, False
        ws = wb["アカウント設定"]

        def _parse_flag(val, fallback: int) -> int:
            s = normalize_text(val).lower()
            if not s:
                return fallback
            if s.startswith("0") or s in ("off", "false", "無効", "no", "しない") or ("off" in s and "on" not in s):
                return 0
            if s.startswith("1") or s in ("on", "true", "有効", "yes", "する") or "有効" in s:
                return 1
            return fallback

        def _parse_num(val, fallback: float, min_val: float = 0.0) -> float:
            s = normalize_text(val)
            m = re.search(r"(\d+(?:\.\d+)?)", s)
            if not m:
                return fallback
            return max(min_val, float(m.group(1)))

        for r in range(1, ws.max_row + 1):
            label = normalize_text(ws.cell(r, 1).value)
            if not label:
                continue
            val = ws.cell(r, 2).value
            if "画面表示" in label:
                defaults["show_browser"] = _parse_flag(val, 1)
            elif "同時稼働ガード" in label:
                defaults["concurrent_guard"] = _parse_flag(val, 1)
            elif "ステルス" in label or "環境整合" in label:
                defaults["stealth_env"] = _parse_flag(val, 1)
            elif "起動時ウォームアップ" in label:
                defaults["startup_warmup"] = _parse_flag(val, 1)
            elif "待機中ウォームアップ" in label:
                defaults["idle_warmup"] = _parse_flag(val, 1)
            elif "同一AI再試行回数" in label:
                defaults["ai_same_retry_count"] = max(1, min(10, int(round(_parse_num(val, 3.0, 1.0)))))
            elif "同一AI再試行" in label or "生成不可時" in label:
                defaults["ai_same_retry_enabled"] = _parse_flag(val, 1)
            elif "スキップ時待機時間最小" in label:
                defaults["ai_skip_wait_min"] = _parse_num(val, 0.0, 0.0)
            elif "スキップ時待機時間最大" in label:
                defaults["ai_skip_wait_max"] = _parse_num(val, 0.0, 0.0)
            elif "スキップ時DB登録" in label:
                defaults["ai_skip_db_enabled"] = _parse_flag(val, 0)
            elif "AI出力NG語句チェック" in label or "NG語句チェック" in label:
                defaults["ai_ng_check_enabled"] = _parse_flag(val, 1)

        if defaults["ai_skip_wait_max"] < defaults["ai_skip_wait_min"]:
            defaults["ai_skip_wait_max"] = defaults["ai_skip_wait_min"]
        return defaults, True
    except Exception:
        return defaults, False


def load_ai_ng_words_from_excel(excel_path: str) -> tuple[list[str], bool]:
    """
    「AI出力NG語句」シートから有効(1=ON)なNG語句リストを読み込む。
    戻り値: (enabled_words, has_sheet_bool)
    """
    if not excel_path or not os.path.exists(excel_path):
        return list(DEFAULT_AI_NG_WORDS_LIST), False
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        if "AI出力NG語句" not in wb.sheetnames:
            return list(DEFAULT_AI_NG_WORDS_LIST), False
        ws = wb["AI出力NG語句"]
        words: list[str] = []
        seen: set[str] = set()
        for r in range(2, ws.max_row + 1):
            w = str(ws.cell(r, 1).value or "").strip()
            if not w:
                continue
            raw_en = normalize_text(ws.cell(r, 2).value).lower()
            is_on = not (raw_en.startswith("0") or raw_en in ("off", "false", "無効", "no"))
            if is_on and w.lower() not in seen:
                seen.add(w.lower())
                words.append(w)
        return words, True
    except Exception:
        return list(DEFAULT_AI_NG_WORDS_LIST), False


def _detect_sheet_layout(ws, sheet_name: str = ""):
    """
    通常テーマシート（1〜2行目テーマ設定 + 4行目ヘッダー）
    AIポストシート（1〜2行目基本設定 + 3〜4行目AIエンジン設定 + 下段プロンプト一覧）
    旧シート（1行目ヘッダー）をすべて判別する
    """
    a1 = normalize_text(ws.cell(1, 1).value)
    b1 = normalize_text(ws.cell(1, 2).value)
    c1 = normalize_text(ws.cell(1, 3).value)
    sname_low = normalize_text(sheet_name or getattr(ws, "title", "")).lower()

    eng_hdr_r = None
    for rr in range(1, min(ws.max_row, 12) + 1):
        if "AIエンジン" in normalize_text(ws.cell(rr, 1).value):
            eng_hdr_r = rr
            break

    is_non_post_sheet = ("自動削除" in sname_low) or ("アカウント設定" in sname_low) or ("ng語句" in sname_low)
    is_ai = (not is_non_post_sheet) and (
        (eng_hdr_r is not None)
        or any("プロンプト項目" in normalize_text(ws.cell(rr, 1).value) for rr in range(1, min(ws.max_row, 14) + 1))
        or sname_low.startswith("aiポスト")
        or sname_low == "ai"
        or ("ai" in sname_low)
    )
    has_theme_banner = ("実行時間" in a1) and ("曜日" in b1 or "間隔" in c1)

    settings = {
        "time_range": "0:00-0:00",
        "weekdays": "毎日",
        "min_interval": 120 * 60,
        "max_interval": 360 * 60,
        "mode": 1,
        "enabled": True,
        "memo": "",
        "ai_engine": "duckai",
        "ai_model": "",
        "ai_fallback": "",
        "ai_window_link": "1",
        "ai_api_or_url": "",
        "ai_hashtags": "",
        "ai_same_retry_enabled": "1",
        "ai_ng_words": "",
        "ai_same_retry_count": "3",
        "ai_skip_wait_range": "0",
        "ai_skip_wait_min": "0",
        "ai_skip_wait_max": "0",
        "ai_skip_db_enabled": "0",
        "ai_ng_check_enabled": "1",
    }

    if has_theme_banner:
        col_map: dict[str, int] = {}
        for col_i in range(1, min(ws.max_column, 10) + 1):
            hdr_t = normalize_text(ws.cell(1, col_i).value).lower()
            if not hdr_t:
                continue
            if "実行時間" in hdr_t:
                col_map["time_range"] = col_i
            elif "曜日" in hdr_t:
                col_map["weekdays"] = col_i
            elif "間隔" in hdr_t:
                col_map["interval"] = col_i
            elif "モード" in hdr_t or hdr_t == "mode":
                col_map["mode"] = col_i
            elif "有効" in hdr_t or "状態" in hdr_t or hdr_t == "active":
                col_map["active"] = col_i
            elif "メモ" in hdr_t or hdr_t == "memo":
                col_map["memo"] = col_i

        settings["time_range"] = normalize_text(ws.cell(2, col_map.get("time_range", 1)).value) or "0:00-0:00"
        settings["weekdays"] = normalize_text(ws.cell(2, col_map.get("weekdays", 2)).value) or "毎日"
        iv_min, iv_max = parse_interval_seconds(ws.cell(2, col_map.get("interval", 3)).value)
        settings["min_interval"] = iv_min
        settings["max_interval"] = iv_max

        act_col = col_map.get("active")
        mode_col = col_map.get("mode")
        memo_col = col_map.get("memo")
        if act_col is None:
            d2_low = normalize_text(ws.cell(2, 4).value).lower()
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
            settings["mode"] = parse_post_mode(ws.cell(2, mode_col).value)
        settings["enabled"] = _parse_active_flag_bool(ws.cell(2, act_col).value, default=True)
        if memo_col is not None:
            settings["memo"] = str(ws.cell(2, memo_col).value or "").strip()

    header_row = None
    scan_start = (5 if is_ai else 3) if has_theme_banner else 1
    scan_end = min(45, max(ws.max_row, 25))
    header_keywords = (
        "ツイート文章",
        "ポスト文章",
        "ツイート本文",
        "ポスト本文",
        "本文",
        "text",
        "aiプロンプト / テーマ指示文",
        "aiプロンプト / 個別テーマ指示(空欄時は上の【プロンプト】を使用)",
        "aiプロンプト / 個別テーマ指示（空欄時は上の【プロンプト】を使用）",
        "aiプロンプト",
        "プロンプト",
    )
    for r in range(scan_start, scan_end + 1):
        max_c = min(ws.max_column, 12)
        start_c = 2 if max_c >= 2 else 1
        vals = [normalize_text(ws.cell(r, c).value).lower() for c in range(start_c, max_c + 1)]
        if any(v in header_keywords or v.startswith("aiプロンプト") for v in vals):
            header_row = r
            break

    if header_row is None:
        header_row = (24 if is_ai else 4) if has_theme_banner else 1

    if is_ai:
        if eng_hdr_r is not None and eng_hdr_r + 1 <= ws.max_row:
            ev_r = eng_hdr_r + 1
            eng = normalize_text(ws.cell(ev_r, 1).value).lower()
            if eng:
                settings["ai_engine"] = eng
            settings["ai_model"] = str(ws.cell(ev_r, 2).value or "").strip()
            settings["ai_fallback"] = str(ws.cell(ev_r, 3).value or "").strip()
            raw_win = normalize_text(ws.cell(ev_r, 4).value).lower()
            settings["ai_window_link"] = "0" if raw_win in ("0", "off", "false", "無効", "no") else "1"
            settings["ai_api_or_url"] = str(ws.cell(ev_r, 5).value or "").strip()
            settings["ai_hashtags"] = str(ws.cell(ev_r, 6).value or "").strip()

        for ctrl_r in range(3, min(10, ws.max_row + 1)):
            joined_hdr = " ".join(normalize_text(ws.cell(ctrl_r, c).value) for c in range(1, 7))
            if ("NG語句" in joined_hdr) or ("同一AIリトライ" in joined_hdr) or ("スキップ時待機時間" in joined_hdr) or ("スキップ時DB" in joined_hdr):
                val_r = ctrl_r + 1
                if val_r <= ws.max_row:
                    raw_re = normalize_text(ws.cell(val_r, 1).value).lower()
                    if raw_re in ("0", "off", "false", "無効", "no"):
                        settings["ai_same_retry_enabled"] = "0"
                    elif raw_re:
                        settings["ai_same_retry_enabled"] = "1"
                    settings["ai_ng_words"] = str(ws.cell(val_r, 2).value or "").strip()
                    raw_cnt = normalize_text(ws.cell(val_r, 3).value)
                    if raw_cnt:
                        try:
                            settings["ai_same_retry_count"] = str(max(1, min(10, int(float(raw_cnt)))))
                        except Exception:
                            settings["ai_same_retry_count"] = "3"
                    raw_wait = str(ws.cell(val_r, 4).value or "").strip()
                    if raw_wait:
                        settings["ai_skip_wait_range"] = raw_wait
                    raw_db = normalize_text(ws.cell(val_r, 5).value).lower()
                    if raw_db in ("0", "off", "false", "無効", "no"):
                        settings["ai_skip_db_enabled"] = "0"
                    elif raw_db:
                        settings["ai_skip_db_enabled"] = "1"
                break

        ai_lbl_map = {
            # 新14項目 (導入文〜出力ルール)
            "00. 導入文": "ai_intro",
            "00 導入文": "ai_intro",
            "導入文": "ai_intro",
            "固定プロンプト": "ai_intro",
            "01. あなたの役割": "ai_role",
            "01 あなたの役割": "ai_role",
            "あなたの役割": "ai_role",
            "02. キャラ設定": "ai_persona",
            "02 キャラ設定": "ai_persona",
            "キャラ設定": "ai_persona",
            "03. ターゲット層": "ai_target_audience",
            "03 ターゲット層": "ai_target_audience",
            "ターゲット層": "ai_target_audience",
            "04. ポストの目的": "ai_post_purpose",
            "04 ポストの目的": "ai_post_purpose",
            "ポストの目的": "ai_post_purpose",
            "05. アカウント知識DB": "ai_knowledge",
            "05 アカウント知識DB": "ai_knowledge",
            "アカウント知識db": "ai_knowledge",
            "アカウント知識DB": "ai_knowledge",
            "06. 投稿テーマ(切り口)": "ai_post_theme",
            "06 投稿テーマ(切り口)": "ai_post_theme",
            "投稿テーマ(切り口)": "ai_post_theme",
            "07. 具体的なCTA(行動喚起)": "ai_post_goal",
            "07 具体的なCTA(行動喚起)": "ai_post_goal",
            "具体的なCTA(行動喚起)": "ai_post_goal",
            "具体的なCTA": "ai_post_goal",
            "08. 口調・文体ルール": "ai_tone_rules",
            "08 口調・文体ルール": "ai_tone_rules",
            "口調・文体ルール": "ai_tone_rules",
            "09. 今回のポスト条件・依頼内容": "ai_post_conditions",
            "09 今回のポスト条件・依頼内容": "ai_post_conditions",
            "今回のポスト条件・依頼内容": "ai_post_conditions",
            "10. ポスト作成指示": "ai_main_prompt",
            "10 ポスト作成指示": "ai_main_prompt",
            "ポスト作成指示": "ai_main_prompt",
            "11. 作成方針(自動選定)": "ai_creation_policy",
            "11 作成方針(自動選定)": "ai_creation_policy",
            "作成方針(自動選定)": "ai_creation_policy",
            "12. NGルール": "ai_ng_rules",
            "12 NGルール": "ai_ng_rules",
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
        }
        profile_scan_start = 6
        for pr_hdr in range(4, min(header_row, 15)):
            if "プロンプト項目" in normalize_text(ws.cell(pr_hdr, 1).value):
                profile_scan_start = pr_hdr + 1
                break
        profile_scan_end = min(ws.max_row, max(header_row - 1, profile_scan_start), 45)
        captured_rows: list[dict] = []
        for pr in range(profile_scan_start, profile_scan_end + 1):
            raw_col_a = str(ws.cell(pr, 1).value or "").strip()
            p_lbl = normalize_text(raw_col_a).lstrip("#").strip()
            if not p_lbl:
                continue
            if ("プロンプト項目" in p_lbl) or ("同一AIリトライ" in p_lbl) or ("利用可能" in p_lbl) or p_lbl.startswith("【①") or p_lbl.startswith("【ログイン"):
                continue
            p_lbl_sp = re.sub(r"\s+", " ", p_lbl)
            target_key = ai_lbl_map.get(p_lbl) or ai_lbl_map.get(p_lbl_sp)
            if not target_key:
                stripped = re.sub(r"^\d+[\.．\s]*", "", p_lbl_sp).strip()
                target_key = ai_lbl_map.get(stripped)
            val_s = str(ws.cell(pr, 2).value or "").strip()
            if target_key or (val_s and not p_lbl.startswith("※")):
                captured_rows.append({"label": raw_col_a, "value": val_s})
            if target_key and not target_key.startswith("_legacy_"):
                settings[target_key] = val_s

        std_14 = {
            "導入文", "あなたの役割", "キャラ設定", "ターゲット層", "ポストの目的", "アカウント知識DB",
            "投稿テーマ(切り口)", "具体的なCTA(行動喚起)", "口調・文体ルール", "今回のポスト条件・依頼内容",
            "ポスト作成指示", "作成方針(自動選定)", "NGルール", "出力ルール",
        }
        norm_caps = [normalize_text(x["label"]).lstrip("#").strip() for x in captured_rows]
        if norm_caps and (len(captured_rows) != 14 or any(l not in std_14 for l in norm_caps)):
            settings["_custom_profile_rows"] = captured_rows

    text_col = 2
    post_time_col = 3 if (has_theme_banner or is_ai) else None
    img_col = 4 if (has_theme_banner or is_ai) else 3
    status_col = 5 if (has_theme_banner or is_ai) else 4
    date_col = 6 if (has_theme_banner or is_ai) else 5
    delete_time_col = 7 if (has_theme_banner and not is_ai) else None

    for c in range(1, ws.max_column + 1):
        h = normalize_text(ws.cell(header_row, c).value).lower()
        if h in header_keywords or h.startswith("aiプロンプト"):
            text_col = c
        elif h in ("投稿時間", "投稿時間帯", "時間指定", "post_time", "time"):
            post_time_col = c
        elif h in ("画像パス", "画像", "画像フォルダ", "image_path", "image"):
            img_col = c
        elif h in ("ステータス", "status", "有効/無効"):
            status_col = c
        elif h in ("投稿日時", "posted_at", "最終生成日時"):
            date_col = c
        elif "削除時間" in h or h in ("delete_time", "auto_delete"):
            delete_time_col = c

    return {
        "is_ai": is_ai,
        "has_theme_banner": has_theme_banner,
        "settings": settings,
        "header_row": header_row,
        "text_col": text_col,
        "post_time_col": post_time_col,
        "img_col": img_col,
        "status_col": status_col,
        "date_col": date_col,
        "delete_time_col": delete_time_col,
    }


def reset_all_tweets_status(excel_path: str, sheet_name: str, header_row: int, text_col: int, status_col: int, date_col: int | None = None):
    try:
        wb = openpyxl.load_workbook(excel_path)
        if sheet_name not in wb.sheetnames:
            return
        ws = wb[sheet_name]
        for r in range(header_row + 1, ws.max_row + 1):
            if ws.cell(r, text_col).value:
                st_cell = ws.cell(r, status_col)
                st_cell.value = ""
                st_cell.fill = PatternFill(
                    start_color="F1F5F9" if r % 2 == 0 else "FFFFFF",
                    end_color="F1F5F9" if r % 2 == 0 else "FFFFFF",
                    fill_type="solid"
                )
                if date_col:
                    ws.cell(r, date_col).value = ""
        wb.save(excel_path)
        logger.info(f"[{os.path.basename(excel_path)} / {sheet_name}] 全ポスト完了のためステータスを自動リセットしました。")
    except Exception as e:
        logger.warning(f"ステータスリセットエラー ({sheet_name}): {e}")


def load_theme_sheets(excel_path: str, handle: str = "", now_dt: datetime | None = None) -> list[dict]:
    """
    1つのアカウントExcel内の全シート（固定テーマ + AIポストシート）を読み込む。
    """
    themes = []
    if not excel_path or not os.path.exists(excel_path):
        return themes
    if now_dt is None:
        now_dt = datetime.now()

    try:
        acc_runtime_cfg, has_acc_settings_sheet = load_account_runtime_settings(excel_path)
        sheet_ng_words_list, has_ng_words_sheet = load_ai_ng_words_from_excel(excel_path)
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        for sheet_name in wb.sheetnames:
            if sheet_name in LEGACY_IGNORED_SHEETS:
                continue
            ws = wb[sheet_name]
            layout = _detect_sheet_layout(ws, sheet_name=sheet_name)
            st = layout["settings"]
            is_ai = layout["is_ai"]
            if is_ai:
                if has_acc_settings_sheet:
                    st["ai_same_retry_enabled"] = str(acc_runtime_cfg["ai_same_retry_enabled"])
                    st["ai_same_retry_count"] = str(acc_runtime_cfg["ai_same_retry_count"])
                    st["ai_skip_wait_min"] = str(acc_runtime_cfg["ai_skip_wait_min"])
                    st["ai_skip_wait_max"] = str(acc_runtime_cfg["ai_skip_wait_max"])
                    st["ai_skip_wait_range"] = f"{acc_runtime_cfg['ai_skip_wait_min']}~{acc_runtime_cfg['ai_skip_wait_max']}分"
                    st["ai_skip_db_enabled"] = str(acc_runtime_cfg["ai_skip_db_enabled"])
                    st["ai_ng_check_enabled"] = str(acc_runtime_cfg["ai_ng_check_enabled"])
                ng_check_on = str(st.get("ai_ng_check_enabled", "1")).strip() != "0"
                if not ng_check_on:
                    st["ai_ng_words"] = ""
                else:
                    merged_ngs: list[str] = []
                    seen_ng: set[str] = set()
                    for w in (sheet_ng_words_list if has_ng_words_sheet else DEFAULT_AI_NG_WORDS_LIST):
                        wl = w.strip()
                        if wl and wl.lower() not in seen_ng:
                            seen_ng.add(wl.lower())
                            merged_ngs.append(wl)
                    legacy_ng_raw = str(st.get("ai_ng_words") or "").strip()
                    if legacy_ng_raw:
                        for w in re.split(r"[,、\n;；]+", legacy_ng_raw):
                            wl = w.strip()
                            if wl and wl.lower() not in seen_ng:
                                seen_ng.add(wl.lower())
                                merged_ngs.append(wl)
                    st["ai_ng_words"] = ",".join(merged_ngs)

            header_row = layout["header_row"]
            text_col = layout["text_col"]
            post_time_col = layout["post_time_col"]
            img_col = layout["img_col"]
            status_col = layout["status_col"]
            date_col = layout["date_col"]
            delete_time_col = layout.get("delete_time_col")

            total_count = 0
            unposted_tweets = []
            eligible_tweets = []
            skipped_by_time_count = 0

            for r in range(header_row + 1, ws.max_row + 1):
                raw_text = ws.cell(r, text_col).value
                text = str(raw_text).strip() if raw_text is not None else ""
                if not text:
                    continue
                total_count += 1

                status = normalize_text(ws.cell(r, status_col).value).lower()
                if is_ai:
                    if status in ("無効", "停止", "off", "false", "0", "disabled", "skipped", "スキップ"):
                        continue
                else:
                    if status in ("posted", "投稿済み", "投稿済", "完了", "skipped", "スキップ"):
                        continue

                raw_pt = ws.cell(r, post_time_col).value if post_time_col else ""
                pt_str = normalize_text(raw_pt)
                raw_img = ws.cell(r, img_col).value if img_col else ""
                raw_del = ws.cell(r, delete_time_col).value if delete_time_col else ""
                del_str = normalize_text(raw_del)

                raw_dt = ws.cell(r, date_col).value if date_col else ""
                item = {
                    "row": r,
                    "raw_text": text,
                    "post_time": pt_str,
                    "raw_img": str(raw_img or "").strip(),
                    "posted_at": str(raw_dt or "").strip(),
                    "delete_time": del_str,
                    "status_col": status_col,
                    "date_col": date_col,
                }
                unposted_tweets.append(item)

                if pt_str and not is_time_in_ranges(pt_str, now_dt=now_dt):
                    skipped_by_time_count += 1
                    continue

                eligible_tweets.append(item)

            if is_ai and total_count == 0:
                # 下段プロンプト行が空の場合でも、上の設定（導入文〜出力ルール）から自動生成可能にする（空欄にはメモを混入しない）
                fallback_prompt = st.get("ai_main_prompt") or ""
                synthetic = {
                    "row": None,
                    "raw_text": fallback_prompt,
                    "post_time": "",
                    "raw_img": "",
                    "posted_at": "",
                    "delete_time": "",
                    "status_col": status_col,
                    "date_col": date_col,
                }
                total_count = 1
                unposted_tweets = [synthetic]
                eligible_tweets = [synthetic]

            themes.append({
                "sheet_name": sheet_name,
                "is_ai": is_ai,
                "settings": st,
                "layout": layout,
                "total_count": total_count,
                "unposted_count": len(unposted_tweets),
                "skipped_by_time_count": skipped_by_time_count,
                "eligible_tweets": eligible_tweets,
            })
    except Exception as e:
        logger.error(f"テーマ読み込みエラー ({os.path.basename(excel_path)}): {e}")
    return themes


def _parse_posted_at_dt(val: str) -> datetime | None:
    s = str(val or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, fmt)
        except Exception:
            pass
    try:
        return datetime.fromisoformat(s)
    except Exception:
        return None


def _pick_target_tweet(theme: dict) -> dict:
    """
    投稿モードに応じて次の1件を選択する。
    - mode == 1 (ランダム): eligibleからランダム選択
    - mode == 0 (上から順) かつ AIシート:
      「最終生成日時」が未入力の行を上から優先し、全行に日時が入った後は最も古い日時の行を選ぶため、
      最終行が終わると自動で1行目へ戻ってループする。
    """
    eligible = theme["eligible_tweets"]
    mode = theme.get("settings", {}).get("mode", 1)
    if mode == 1:
        return random.choice(eligible)
    if theme.get("is_ai") and len(eligible) > 1:
        def _ai_seq_key(item: dict):
            dt = _parse_posted_at_dt(item.get("posted_at", ""))
            row_num = int(item.get("row") or 0)
            if dt is None:
                return (0, datetime.min, row_num)
            return (1, dt, row_num)
        return min(eligible, key=_ai_seq_key)
    return eligible[0]


def _peek_next_target_tweet(theme: dict, current_tweet: dict) -> tuple[dict | None, str]:
    """
    今回の投稿が完了したあと、次回どの行が選ばれるかを予測して (next_item, note) を返す。
    """
    eligible = theme.get("eligible_tweets") or []
    mode = theme.get("settings", {}).get("mode", 1)
    if mode == 1:
        return None, f"ランダム選択（候補 {len(eligible)} 件から抽選）"
    if theme.get("is_ai"):
        if len(eligible) <= 1:
            return (eligible[0] if eligible else None), ("1件ループ" if eligible else "候補なし")

        cur_row = current_tweet.get("row")
        def _sim_key(item: dict):
            if item is current_tweet or (cur_row is not None and item.get("row") == cur_row):
                # 今回分が完了して最新日時になった状態をシミュレート
                return (1, datetime.max, int(item.get("row") or 0))
            dt = _parse_posted_at_dt(item.get("posted_at", ""))
            row_num = int(item.get("row") or 0)
            if dt is None:
                return (0, datetime.min, row_num)
            return (1, dt, row_num)

        nxt = min(eligible, key=_sim_key)
        return nxt, ""

    # 固定ポスト (0: 上から順)
    rest = [it for it in eligible if it is not current_tweet]
    if rest:
        return rest[0], ""
    return None, "なし（今回で残り未投稿0件）"


def _format_theme_item_for_log(item: dict | None, eligible: list[dict] | None = None) -> str:
    if not item:
        return "-"
    raw = str(item.get("raw_text") or "").strip()
    m_theme = re.search(r"【今回の発信テーマ】\s*(.+)", raw)
    m_topic = re.search(r"【今回の切り口・トピック】\s*(.+)", raw)
    if m_theme and m_topic:
        summary = f"{m_topic.group(1).strip()}（{m_theme.group(1).strip()}）"
    elif m_topic:
        summary = m_topic.group(1).strip()
    elif m_theme:
        summary = m_theme.group(1).strip()
    else:
        one_line = " ／ ".join(ln.strip() for ln in raw.splitlines() if ln.strip())
        summary = one_line[:70] + ("..." if len(one_line) > 70 else "")

    idx_lbl = ""
    if eligible:
        for i, it in enumerate(eligible, start=1):
            if it is item or (item.get("row") is not None and it.get("row") == item.get("row")):
                idx_lbl = f"{i}/{len(eligible)} "
                break
    row_num = item.get("row")
    row_lbl = f"行{row_num}" if row_num else "メモ指示"
    return f"[{idx_lbl}{row_lbl}] {summary}"


def _log_current_and_next_theme(handle: str, sheet_name: str, theme: dict, target_tweet: dict) -> None:
    eligible = theme.get("eligible_tweets") or []
    cur_desc = _format_theme_item_for_log(target_tweet, eligible)
    nxt_item, nxt_note = _peek_next_target_tweet(theme, target_tweet)
    if nxt_item is not None:
        nxt_desc = _format_theme_item_for_log(nxt_item, eligible)
        if nxt_note:
            nxt_desc = f"{nxt_desc} ({nxt_note})"
    else:
        nxt_desc = nxt_note or "未定"
    logger.info(f"🎯 [{handle}] シート「{sheet_name}」 今のテーマ -> {cur_desc}")
    logger.info(f"⏭️ [{handle}] シート「{sheet_name}」 次のテーマ -> {nxt_desc}")


def update_excel_status(excel_path: str, sheet_name: str, row_idx: int, status_col: int, date_col: int, status_text: str):
    if not row_idx:
        return
    for attempt in range(3):
        try:
            wb = openpyxl.load_workbook(excel_path)
            if sheet_name not in wb.sheetnames:
                return
            ws = wb[sheet_name]
            if status_col:
                st_cell = ws.cell(row_idx, status_col)
                st_cell.value = status_text

                st_low = status_text.lower()
                if st_low in ("posted", "投稿済み", "投稿済", "完了", "有効"):
                    st_cell.fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
                    st_cell.font = Font(name="Yu Gothic UI", size=10, bold=True, color="15803D")
                elif st_low in ("skipped", "スキップ"):
                    st_cell.fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
                    st_cell.font = Font(name="Yu Gothic UI", size=10, bold=False, color="475569")
                elif st_low in ("failed", "失敗", "エラー"):
                    st_cell.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
                    st_cell.font = Font(name="Yu Gothic UI", size=10, bold=True, color="B91C1C")

            if date_col:
                ws.cell(row_idx, date_col).value = datetime.now().strftime("%Y/%m/%d %H:%M:%S")
            wb.save(excel_path)
            logger.info(f"Excel更新完了: [{sheet_name}] 行{row_idx} -> {status_text}")
            return
        except PermissionError:
            time.sleep(2)
        except Exception as e:
            logger.warning(f"Excel更新エラー: {e}")
            break


# 画像・動画ブロック（Twitter/Xへのアップロード通信は絶対に遮断しない）
def apply_media_blocking(page):
    def route_filter(route):
        req = route.request
        if "upload.twitter.com" in req.url or "upload.x.com" in req.url or "blob:" in req.url or req.method != "GET":
            return route.continue_()

        if req.resource_type in ["image", "media", "font"]:
            return route.abort()
        url_clean = req.url.lower().split("?")[0]
        if any(url_clean.endswith(ext) for ext in [".png", ".jpg", ".jpeg", ".gif", ".webp", ".mp4", ".webm", ".woff", ".woff2", ".ttf"]):
            return route.abort()
        return route.continue_()
    try:
        page.route("**/*", route_filter)
        logger.info("⚡ メディア通信ブロック稼働中 (画像アップロード通信は正常許可)")
    except Exception:
        pass


def check_for_errors_or_duplicates(page):
    duplicate_texts = ["すでに同じツイートを送信済みです", "重複したポストです", "You have already sent this"]
    error_texts = ["エラーが発生しました", "送信できませんでした", "Something went wrong"]
    try:
        content = page.content()
        for dup in duplicate_texts:
            if dup in content:
                return "duplicate"
        for err in error_texts:
            if err in content:
                return "general_error"
    except Exception:
        pass
    return None


def _extract_rest_id_from_create_tweet_payload(obj) -> str:
    if isinstance(obj, dict):
        if "create_tweet" in obj and isinstance(obj["create_tweet"], dict):
            res = _extract_rest_id_from_create_tweet_payload(obj["create_tweet"])
            if res:
                return res
        if "tweet_results" in obj and isinstance(obj["tweet_results"], dict):
            res = _extract_rest_id_from_create_tweet_payload(obj["tweet_results"])
            if res:
                return res
        rid = obj.get("rest_id")
        if isinstance(rid, str) and rid.isdigit():
            return rid
        for v in obj.values():
            if isinstance(v, (dict, list)):
                res = _extract_rest_id_from_create_tweet_payload(v)
                if res:
                    return res
    elif isinstance(obj, list):
        for item in obj:
            res = _extract_rest_id_from_create_tweet_payload(item)
            if res:
                return res
    return ""


def execute_single_post_attempt(page, text_to_send, image_path, account_name: str = "", out_meta: dict | None = None):
    captured_tweet_id = {"id": ""}

    def _on_create_tweet_resp(resp):
        try:
            if "CreateTweet" not in (resp.url or ""):
                return
            if resp.status != 200:
                return
            data = resp.json()
            rid = _extract_rest_id_from_create_tweet_payload(data)
            if rid:
                captured_tweet_id["id"] = rid
        except Exception:
            pass

    listener_attached = False
    try:
        if is_stop_requested():
            return "aborted"
        try:
            page.on("response", _on_create_tweet_resp)
            listener_attached = True
        except Exception:
            pass

        page.goto("https://x.com/compose/post", wait_until="domcontentloaded", timeout=30000)
        if is_stop_requested():
            return "aborted"

        susp_msg = check_suspension_or_lock(page)
        if susp_msg:
            save_account_screenshot(page, account_name, "suspended")
            return f"suspended:{susp_msg}"

        editor = page.locator('div[role="textbox"]').first
        try:
            editor.wait_for(state="visible", timeout=10000)
        except Exception:
            if is_stop_requested():
                return "aborted"
            susp_msg = check_suspension_or_lock(page)
            if susp_msg:
                save_account_screenshot(page, account_name, "suspended")
                return f"suspended:{susp_msg}"
            save_account_screenshot(page, account_name, "error_textbox_missing")
            return "general_error"

        if is_stop_requested():
            return "aborted"

        try:
            page.bring_to_front()
        except Exception:
            pass
        box = editor.bounding_box()
        if box:
            page.mouse.move(
                box["x"] + box["width"] * random.uniform(0.35, 0.65),
                box["y"] + box["height"] * random.uniform(0.35, 0.65),
                steps=random.randint(4, 8),
            )
            time.sleep(random.uniform(0.08, 0.18))
            page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
        else:
            editor.click()

        time.sleep(random.uniform(0.25, 0.55))
        human_typing(page, text_to_send)
        time.sleep(random.uniform(0.35, 0.75))
        try:
            expected_compact = re.sub(r"\s+", "", text_to_send or "")
            actual_compact = re.sub(r"\s+", "", editor.inner_text() or "")
            if expected_compact and len(actual_compact) < int(len(expected_compact) * 0.85):
                logger.warning(f"⚠️ 入力欄の文字欠け検知 ({len(actual_compact)}/{len(expected_compact)}文字) -> 人間入力で再入力します。")
                try:
                    editor.click()
                except Exception:
                    pass
                time.sleep(0.10)
                page.keyboard.press("Control+a")
                page.keyboard.press("Backspace")
                time.sleep(0.18)
                human_typing(page, text_to_send)
                time.sleep(0.25)
        except Exception:
            pass

        btn = page.locator('[data-testid="tweetButton"]').first
        if image_path and os.path.exists(image_path):
            try:
                logger.info(f"📸 画像ファイルを添付中: {os.path.basename(image_path)}")
                file_input = page.locator("input[type='file'][data-testid='fileInput']").first
                file_input.set_input_files(image_path)
                img_deadline = time.time() + 6.0
                while time.time() < img_deadline:
                    if is_stop_requested():
                        return "aborted"
                    try:
                        att = page.locator('[data-testid="attachments"], [aria-label*="削除"], [aria-label*="Remove"]').first
                        if att.count() > 0 and att.is_visible(timeout=150) and btn.is_enabled():
                            break
                    except Exception:
                        pass
                    time.sleep(0.2)
                time.sleep(0.25)
            except Exception as img_err:
                logger.warning(f"画像添付エラー: {img_err}")

        if is_stop_requested():
            return "aborted"

        try:
            btn.wait_for(state="visible", timeout=4000)
            if btn.is_disabled() and (text_to_send or "").strip():
                page.keyboard.type(" ")
                page.keyboard.press("Backspace")
                time.sleep(0.12)
            btn_box = btn.bounding_box()
            if btn_box:
                page.mouse.move(btn_box["x"] + btn_box["width"] / 2, btn_box["y"] + btn_box["height"] / 2, steps=2)
                time.sleep(0.06)
            btn.click()
        except Exception:
            page.keyboard.press("Control+Enter")

        post_start = time.time()
        post_deadline = post_start + 4.5
        while time.time() < post_deadline:
            elapsed = time.time() - post_start
            if elapsed >= 0.6:
                err_early = check_for_errors_or_duplicates(page)
                if err_early:
                    save_account_screenshot(page, account_name, f"error_{err_early}")
                    return err_early
                susp_early = check_suspension_or_lock(page)
                if susp_early:
                    save_account_screenshot(page, account_name, "suspended")
                    return f"suspended:{susp_early}"
                try:
                    cur_url = page.url or ""
                    if "/compose/post" not in cur_url or editor.count() == 0 or not editor.is_visible():
                        time.sleep(0.4)
                        break
                except Exception:
                    break
            time.sleep(0.2)

        susp_msg = check_suspension_or_lock(page)
        if susp_msg:
            save_account_screenshot(page, account_name, "suspended")
            return f"suspended:{susp_msg}"

        err_type = check_for_errors_or_duplicates(page)
        if err_type:
            save_account_screenshot(page, account_name, f"error_{err_type}")
            return err_type

        if out_meta is not None:
            posted_url = ""
            if captured_tweet_id["id"] and account_name:
                clean_u = sanitize_filename_part(account_name)
                posted_url = f"https://x.com/{clean_u}/status/{captured_tweet_id['id']}"
            else:
                try:
                    toast_lnk = page.locator('[data-testid="toast"] a[href*="/status/"], a[href*="/status/"]').last
                    if toast_lnk.count() > 0:
                        href = toast_lnk.get_attribute("href") or ""
                        if "/status/" in href:
                            posted_url = href if href.startswith("http") else f"https://x.com{href}"
                except Exception:
                    pass
            if posted_url:
                out_meta["post_url"] = posted_url
                out_meta["tweet_id"] = captured_tweet_id["id"]

        save_account_screenshot(page, account_name, "posted")
        return "success"
    except Exception as e:
        if is_stop_requested():
            return "aborted"
        logger.error(f"投稿実行エラー: {e}")
        save_account_screenshot(page, account_name, "error_exception")
        return "general_error"
    finally:
        if listener_attached:
            try:
                page.remove_listener("response", _on_create_tweet_resp)
            except Exception:
                pass


def post_tweet_with_smart_retry(page, original_text, image_path, account_name: str = "", out_meta: dict | None = None):
    res1 = execute_single_post_attempt(page, original_text, image_path, account_name=account_name, out_meta=out_meta)
    if res1 == "aborted" or is_stop_requested():
        return "aborted"
    if res1.startswith("suspended:"):
        return res1
    if res1 == "success":
        if out_meta is not None:
            out_meta["posted_text"] = original_text
        logger.info("=== ポスト送信完了 ===")
        return "success"

    chosen_emoji = get_unique_random_emoji()
    spaced_text = f"{original_text} {chosen_emoji}"
    logger.warning(f"【送信失敗/重複: {res1}】絵文字「 {chosen_emoji} 」を付与してリトライ...")
    try:
        page.keyboard.press("Escape")
        time.sleep(1)
    except Exception:
        pass

    if is_stop_requested():
        return "aborted"

    res2 = execute_single_post_attempt(page, spaced_text, image_path, account_name=account_name, out_meta=out_meta)
    if res2 == "aborted" or is_stop_requested():
        return "aborted"
    if res2.startswith("suspended:"):
        return res2
    if res2 == "success":
        if out_meta is not None:
            out_meta["posted_text"] = spaced_text
        logger.info(f"=== リトライによりポスト送信完了（絵文字: {chosen_emoji}） ===")
        return "success"

    logger.error("【リトライも失敗】スキップして次へ進みます。")
    try:
        page.keyboard.press("Escape")
        time.sleep(1)
    except Exception:
        pass
    return "skipped"


# ==========================================
# 自動ポスト削除設定・キュー・遅延待ち対応削除処理
# ==========================================
def load_auto_delete_settings_for_account(excel_path: str) -> dict[str, dict]:
    defaults = {
        "fixed": {"kind": "fixed", "enabled": 0, "min_time": 30, "max_time": 60, "max_count": 0, "unit": "分"},
        "ai": {"kind": "ai", "enabled": 1, "min_time": 1, "max_time": 10, "max_count": 0, "unit": "秒"},
    }
    if not excel_path or not os.path.exists(excel_path):
        return defaults
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        if "自動削除設定" not in wb.sheetnames:
            return defaults
        ws = wb["自動削除設定"]
        for r in range(2, min(ws.max_row, 20) + 1):
            act = normalize_text(ws.cell(r, 1).value)
            if not act:
                continue
            act_low = act.lower()
            kind = "fixed" if ("固定" in act or act_low.startswith("fixed")) else ("ai" if "ai" in act_low else None)
            if not kind:
                continue
            raw_en = normalize_text(ws.cell(r, 3).value).lower()
            en_val = 1 if raw_en in ("1", "on", "true", "有効", "はい", "yes") else 0
            try:
                mn = max(0, int(float(normalize_text(ws.cell(r, 4).value) or defaults[kind]["min_time"])))
            except Exception:
                mn = defaults[kind]["min_time"]
            try:
                mx = max(mn, int(float(normalize_text(ws.cell(r, 5).value) or defaults[kind]["max_time"])))
            except Exception:
                mx = max(mn, defaults[kind]["max_time"])
            try:
                mc = max(0, int(float(normalize_text(ws.cell(r, 6).value) or 0)))
            except Exception:
                mc = 0
            raw_u = normalize_text(ws.cell(r, 7).value).lower()
            if raw_u in ("秒", "sec", "secs", "second", "seconds", "s"):
                unit = "秒"
            elif raw_u in ("時間", "時", "hour", "hours", "hr", "hrs", "h"):
                unit = "時間"
            else:
                unit = "分"
            defaults[kind] = {
                "kind": kind,
                "enabled": en_val,
                "min_time": mn,
                "max_time": mx,
                "max_count": mc,
                "unit": unit,
            }
    except Exception:
        pass
    return defaults


def _auto_delete_unit_mult(unit: str) -> int:
    u = normalize_text(unit).lower()
    if u in ("秒", "s", "sec", "second", "seconds"):
        return 1
    if u in ("時間", "時", "h", "hr", "hour", "hours"):
        return 3600
    return 60


def resolve_post_delete_rule(excel_path: str, is_ai: bool, row_delete_time: str = "") -> tuple[bool, int, int]:
    """戻り値: (auto_delete_enabled, delay_seconds, max_count_per_run)"""
    all_cfg = load_auto_delete_settings_for_account(excel_path)
    kind = "ai" if is_ai else "fixed"
    cfg = all_cfg.get(kind, {})
    max_count = int(cfg.get("max_count", 0) or 0)

    row_raw = normalize_text(row_delete_time)
    if (not is_ai) and row_raw:
        low_r = row_raw.lower()
        if low_r in ("0", "off", "false", "無効", "なし", "削除しない"):
            return False, 0, max_count
        min_s, max_s = parse_interval_seconds(row_raw)
        delay = random.randint(min(min_s, max_s), max(min_s, max_s))
        return True, max(1, delay), max_count

    if int(cfg.get("enabled", 0) or 0) != 1:
        return False, 0, max_count
    mult = _auto_delete_unit_mult(cfg.get("unit", "分"))
    min_s = max(1, int(cfg.get("min_time", 1)) * mult)
    max_s = max(min_s, int(cfg.get("max_time", min_s)) * mult)
    delay = random.randint(min_s, max_s) if min_s < max_s else min_s
    return True, delay, max_count


def _get_auto_delete_queue_path() -> str:
    return os.path.join(get_app_dir(), AUTO_DELETE_QUEUE_FILE)


def load_auto_delete_queue() -> list[dict]:
    p = _get_auto_delete_queue_path()
    if not os.path.exists(p):
        return []
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict)]
    except Exception:
        pass
    return []


def save_auto_delete_queue(items: list[dict]):
    p = _get_auto_delete_queue_path()
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(items[-500:], f, ensure_ascii=False, indent=2)
    except Exception as e:
        logger.warning(f"自動削除キュー保存エラー: {e}")


def enqueue_auto_delete(
    clean_id: str,
    handle: str,
    post_url: str,
    post_text: str,
    kind: str,
    delay_sec: int,
    max_count: int = 0,
    tweet_id: str = "",
) -> dict:
    now_dt = datetime.now()
    del_dt = now_dt + timedelta(seconds=max(1, int(delay_sec)))
    entry = {
        "id": f"{clean_id}_{now_dt.strftime('%Y%m%d%H%M%S')}_{random.randint(100, 999)}",
        "clean_id": clean_id,
        "handle": handle,
        "kind": kind,
        "post_url": post_url or "",
        "tweet_id": tweet_id or "",
        "text_snippet": (post_text or "").strip()[:80],
        "posted_at": now_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "delete_at": del_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "max_count": int(max_count or 0),
        "attempts": 0,
        "status": "pending",
    }
    q = load_auto_delete_queue()
    q.append(entry)
    save_auto_delete_queue(q)
    return entry


def _mark_auto_delete_entry(entry_id: str, status: str, attempts: int | None = None, delay_retry_sec: int = 0):
    q = load_auto_delete_queue()
    changed = False
    for it in q:
        if it.get("id") == entry_id:
            it["status"] = status
            if attempts is not None:
                it["attempts"] = attempts
            if delay_retry_sec > 0:
                it["delete_at"] = (datetime.now() + timedelta(seconds=delay_retry_sec)).strftime("%Y-%m-%d %H:%M:%S")
            it["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            changed = True
            break
    if changed:
        # 完了済み・失敗確定が溜まりすぎないよう最新200件+pendingだけ保持
        active_or_recent = [x for x in q if x.get("status") == "pending"] + [x for x in q if x.get("status") != "pending"][-200:]
        save_auto_delete_queue(active_or_recent)


def _find_target_article_on_page(page, tweet_id: str = "", text_snippet: str = ""):
    articles = page.locator('article[data-testid="tweet"]')
    cnt = 0
    try:
        cnt = articles.count()
    except Exception:
        cnt = 0
    if cnt <= 0:
        return None
    if tweet_id:
        for i in range(min(cnt, 15)):
            art = articles.nth(i)
            try:
                if art.locator(f'a[href*="/status/{tweet_id}"]').count() > 0:
                    return art
            except Exception:
                pass
    norm_snip = re.sub(r"\s+", "", (text_snippet or "")[:28])
    if norm_snip:
        for i in range(min(cnt, 20)):
            art = articles.nth(i)
            try:
                body_txt = re.sub(r"\s+", "", art.inner_text(timeout=1500) or "")
                if norm_snip in body_txt:
                    return art
            except Exception:
                pass
    if tweet_id:
        return articles.first
    return None


def delete_x_post_with_wait(page, entry: dict, handle: str, clean_id: str) -> tuple[bool, str]:
    """
    Xの該当ポスト（個別URLまたはプロフィール一覧）を開き、
    『・・・』押下後にメニューの『削除』が描画されるまでのラグを明示待機してから削除する。
    """
    post_url = str(entry.get("post_url") or "").strip()
    tweet_id = str(entry.get("tweet_id") or "").strip()
    text_snippet = str(entry.get("text_snippet") or "").strip()
    if not tweet_id and "/status/" in post_url:
        m = re.search(r"/status/(\d+)", post_url)
        if m:
            tweet_id = m.group(1)

    candidate_urls = []
    if post_url:
        candidate_urls.append(post_url)
    profile_url = f"https://x.com/{sanitize_filename_part(clean_id)}"
    if profile_url not in candidate_urls:
        candidate_urls.append(profile_url)

    for nav_url in candidate_urls:
        if is_stop_requested():
            return False, "aborted"
        logger.info(f"[{clean_id}] 🗑️ 削除対象ページを開きます: {nav_url}")
        try:
            page.goto(nav_url, wait_until="domcontentloaded", timeout=25000)
        except Exception as nav_e:
            logger.warning(f"[{clean_id}] 削除ページ遷移エラー ({nav_url}): {nav_e}")
            continue

        # すでに削除済みメッセージが出ているか確認
        try:
            body_html = page.content()
            if any(msg in body_html for msg in ("このポストは削除されました", "このページは存在しません", "Hmm...this page doesn")):
                return True, "already_deleted"
        except Exception:
            pass

        # 投稿カード (article[data-testid="tweet"]) が描画されるまで最大15秒待機
        art_deadline = time.time() + 15.0
        target_art = None
        while time.time() < art_deadline:
            if is_stop_requested():
                return False, "aborted"
            target_art = _find_target_article_on_page(page, tweet_id=tweet_id, text_snippet=text_snippet)
            if target_art is not None:
                try:
                    if target_art.is_visible(timeout=500):
                        break
                except Exception:
                    pass
            time.sleep(0.4)

        if target_art is None:
            continue

        try:
            target_art.scroll_into_view_if_needed(timeout=3000)
        except Exception:
            pass
        time.sleep(0.3)

        # ・・・(caret)を押してから「削除」メニューが表示されるまでラグがあるため最大3回リトライ＋明示待機
        caret_loc = target_art.locator('[data-testid="caret"]').first
        try:
            caret_loc.wait_for(state="visible", timeout=5000)
        except Exception:
            continue

        clicked_delete_menu = False
        for click_try in range(3):
            if is_stop_requested():
                return False, "aborted"
            try:
                caret_loc.click(timeout=3000)
            except Exception:
                try:
                    caret_loc.click(force=True, timeout=3000)
                except Exception:
                    time.sleep(0.5)
                    continue

            # メニュー描画待機（最大6.0秒ポーリング）
            menu_deadline = time.time() + 6.0
            del_btn = None
            while time.time() < menu_deadline:
                if is_stop_requested():
                    return False, "aborted"
                try:
                    items = page.locator('[role="menu"] [role="menuitem"], div[role="menuitem"]')
                    m_cnt = items.count()
                    for mi in range(m_cnt):
                        cand = items.nth(mi)
                        try:
                            if not cand.is_visible(timeout=100):
                                continue
                            txt = normalize_text(cand.inner_text(timeout=200))
                        except Exception:
                            continue
                        if (
                            txt == "削除"
                            or (txt.startswith("削除") and "ブックマーク" not in txt and "リスト" not in txt and "ハイライト" not in txt)
                            or txt.lower() == "delete"
                            or txt.lower().startswith("delete post")
                        ):
                            del_btn = cand
                            break
                except Exception:
                    pass
                if del_btn is not None:
                    break
                time.sleep(0.25)

            if del_btn is not None:
                time.sleep(0.25)
                try:
                    del_btn.click(timeout=3000)
                    clicked_delete_menu = True
                    break
                except Exception:
                    try:
                        del_btn.click(force=True, timeout=3000)
                        clicked_delete_menu = True
                        break
                    except Exception:
                        pass
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            time.sleep(0.6)

        if not clicked_delete_menu:
            continue

        # 確認ダイアログの「削除」ボタン ([data-testid="confirmationSheetConfirm"]) が表示されるまで最大6秒待機
        confirm_btn = page.locator('[data-testid="confirmationSheetConfirm"]').first
        try:
            confirm_btn.wait_for(state="visible", timeout=6000)
            time.sleep(0.2)
            confirm_btn.click(timeout=3000)
            time.sleep(1.2)
            logger.info(f"✅ [{clean_id}] 自動ポスト削除完了: {post_url or text_snippet[:30]}")
            return True, "deleted"
        except Exception:
            # フォールバックでダイアログ内ボタンテキスト検索
            try:
                dlg_btns = page.locator('[role="dialog"] button, [data-testid="confirmationSheetDialog"] button')
                for bi in range(dlg_btns.count()):
                    b_cand = dlg_btns.nth(bi)
                    bt = normalize_text(b_cand.inner_text(timeout=300)).lower()
                    if bt in ("削除", "delete"):
                        b_cand.click(timeout=3000)
                        time.sleep(1.2)
                        logger.info(f"✅ [{clean_id}] 自動ポスト削除完了: {post_url or text_snippet[:30]}")
                        return True, "deleted"
            except Exception:
                pass

    return False, "対象投稿または削除メニューが画面上に見つかりませんでした"


def process_due_auto_deletions(playwright_instance, acc: dict) -> bool:
    """期限が到来した自動削除予約を最大件数(0=全件)に従って削除する"""
    clean_id = acc["clean_id"]
    handle = acc["handle"]
    now_dt = datetime.now()
    queue = load_auto_delete_queue()
    due_entries = []
    for it in queue:
        if it.get("status") != "pending":
            continue
        if str(it.get("clean_id") or "").lower() != clean_id.lower():
            continue
        del_dt = _parse_posted_at_dt(it.get("delete_at", ""))
        if del_dt and now_dt >= del_dt:
            due_entries.append(it)

    if not due_entries:
        return False

    cfg_map = load_auto_delete_settings_for_account(acc.get("excel_path") or "")
    any_worked = False
    fixed_due = [e for e in due_entries if e.get("kind") == "fixed"]
    ai_due = [e for e in due_entries if e.get("kind") != "fixed"]

    batch: list[dict] = []
    fx_limit = int(cfg_map["fixed"].get("max_count", 0) or 0)
    ai_limit = int(cfg_map["ai"].get("max_count", 0) or 0)
    batch.extend(fixed_due[:fx_limit] if fx_limit > 0 else fixed_due)
    batch.extend(ai_due[:ai_limit] if ai_limit > 0 else ai_due)
    if not batch:
        return False

    session_dir = resolve_session_dir(handle)
    acc_rt_del, _ = load_account_runtime_settings(acc.get("excel_path") or "")
    guard_ok_del, guard_path_del, guard_reason_del = _acquire_account_concurrency_guard(
        session_dir, clean_id, enabled=bool(acc_rt_del.get("concurrent_guard", 1))
    )
    if not guard_ok_del:
        logger.warning(f"🛡️ [{clean_id}] 同時稼働ガードにより自動削除を延期しました: {guard_reason_del}")
        return False

    context = None
    set_active_bot_profile(clean_id)
    try:
        context = launch_browser_safely(
            playwright_instance,
            session_dir,
            show_browser=bool(acc_rt_del.get("show_browser", 1)),
            stealth_env=bool(acc_rt_del.get("stealth_env", 1)),
        )
        page = context.pages[0] if len(context.pages) > 0 else context.new_page()
        apply_media_blocking(page)
        if acc.get("auth_token"):
            context.add_cookies([{"name": "auth_token", "value": acc["auth_token"], "domain": ".x.com", "path": "/"}])

        perform_startup_warmup(
            page,
            clean_id,
            session_dir,
            enabled=bool(acc_rt_del.get("startup_warmup", 1)),
        )

        for entry in batch:
            if is_stop_requested():
                break
            ok, msg = delete_x_post_with_wait(page, entry, handle, clean_id)
            any_worked = True
            if ok:
                _mark_auto_delete_entry(entry["id"], "deleted")
            else:
                att = int(entry.get("attempts", 0) or 0) + 1
                if att >= 3:
                    logger.warning(f"❌ [{clean_id}] Post {entry.get('id')} の自動削除を断念({att}/3回目): {msg}")
                    _mark_auto_delete_entry(entry["id"], "failed", attempts=att)
                else:
                    logger.warning(f"⏳ [{clean_id}] Post {entry.get('id')} の自動削除を再試行予定(3分後 / {att}/3回目): {msg}")
                    _mark_auto_delete_entry(entry["id"], "pending", attempts=att, delay_retry_sec=180)
    except Exception as del_err:
        logger.warning(f"⚠️ [{clean_id}] 自動削除バッチ処理エラー: {del_err}")
    finally:
        if context:
            try:
                context.close()
            except Exception:
                pass
        _release_account_concurrency_guard(guard_path_del)
        set_active_bot_profile(None)
    return any_worked


def resolve_session_dir(handle: str) -> str:
    """chrome_launcher.exe と共通のルールでプロファイル保存先を解決"""
    app_sessions = os.path.join(get_app_dir(), "browser_sessions")
    cwd_sessions = os.path.abspath("browser_sessions")
    base_dir = app_sessions if os.path.exists(app_sessions) or not os.path.exists(cwd_sessions) else cwd_sessions
    os.makedirs(base_dir, exist_ok=True)

    clean_id = re.sub(r'[<>:"/\\|?*]', "_", handle.replace("@", "").strip())
    exact_dir = os.path.join(base_dir, clean_id)
    underscore_dir = os.path.join(base_dir, f"_{clean_id}")

    if os.path.exists(exact_dir):
        return os.path.abspath(exact_dir)
    if os.path.exists(underscore_dir):
        return os.path.abspath(underscore_dir)

    os.makedirs(exact_dir, exist_ok=True)
    return os.path.abspath(exact_dir)


def _find_free_local_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def _find_local_browser_exe() -> str | None:
    if HAS_AI_ENGINE and hasattr(ai_post_engine, "find_browser_executable"):
        found = ai_post_engine.find_browser_executable()
        if found:
            return found
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    ]
    for p_exe in candidates:
        if p_exe and os.path.exists(p_exe):
            return p_exe
    for name in ("chrome", "google-chrome", "msedge", "chromium"):
        w = shutil.which(name)
        if w:
            return w
    return None


def _kill_stale_profile_processes(norm_dir: str):
    if sys.platform != "win32":
        return
    try:
        escaped = norm_dir.replace("'", "''")
        ps_cmd = (
            "Get-CimInstance Win32_Process | Where-Object { "
            "($_.Name -eq 'chrome.exe' -or $_.Name -eq 'msedge.exe') -and "
            f"$_.CommandLine -like '*{escaped}*' "
            "} | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
        )
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_cmd],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=8,
        )
        time.sleep(0.25)
    except Exception:
        pass


def _cleanup_stale_session_locks(session_dir: str, force_kill: bool = False):
    """
    該当Xアカウントのプロファイルフォルダのロック残骸を掃除する。
    通常時はロックファイルが存在する場合のみ（または起動失敗リトライ時のみ）重いプロセス走査を行う。
    （※ _AI_DEDICATED_WINDOW には一切触れない）
    """
    norm_dir = os.path.abspath(session_dir)
    if "_AI_DEDICATED_WINDOW" in norm_dir:
        return
    lock_paths = [
        os.path.join(norm_dir, lock_name)
        for lock_name in ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile")
    ]
    has_locks = any(os.path.exists(lp) or os.path.islink(lp) for lp in lock_paths)
    if force_kill or has_locks:
        _kill_stale_profile_processes(norm_dir)
    for lp in lock_paths:
        if os.path.exists(lp) or os.path.islink(lp):
            try:
                os.remove(lp)
            except PermissionError:
                _kill_stale_profile_processes(norm_dir)
                try:
                    os.remove(lp)
                except Exception:
                    pass
            except Exception:
                pass


def _is_context_alive(ctx) -> bool:
    try:
        time.sleep(0.08)
        pages = ctx.pages
        pg = pages[0] if pages else ctx.new_page()
        return not pg.is_closed()
    except Exception:
        return False


class _CdpContextProxy:
    """直接起動した Chrome(CDP接続) を persistent_context と同じ .close() で安全終了させるラッパー"""
    def __init__(self, browser, context, proc):
        self._browser = browser
        self._context = context
        self._proc = proc

    def __getattr__(self, name):
        return getattr(self._context, name)

    def close(self):
        try:
            self._browser.close()
        except Exception:
            pass
        if self._proc is not None:
            try:
                if sys.platform == "win32":
                    subprocess.run(
                        ["taskkill", "/PID", str(self._proc.pid), "/T", "/F"],
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        timeout=5,
                    )
                else:
                    self._proc.terminate()
            except Exception:
                pass


_STARTUP_WARMED_ACCOUNTS: set[str] = set()
_WARMED_CONTEXTS: "weakref.WeakSet[object]" = weakref.WeakSet()
_RECENTLY_REBOUND_DIRS: set[str] = set()


def _is_context_warmed(ctx_obj, page_obj) -> bool:
    for target in (ctx_obj, page_obj):
        if target is None:
            continue
        if getattr(target, "_xbot_startup_warmed", False):
            return True
        try:
            if target in _WARMED_CONTEXTS:
                return True
        except Exception:
            pass
    return False


def _mark_context_warmed(ctx_obj, page_obj) -> None:
    target = ctx_obj if ctx_obj is not None else page_obj
    if target is None:
        return
    try:
        setattr(target, "_xbot_startup_warmed", True)
    except Exception:
        pass
    try:
        _WARMED_CONTEXTS.add(target)
    except Exception:
        pass


def _is_pid_running_local(pid: int) -> bool:
    if not pid or pid <= 0 or pid == os.getpid():
        return False
    try:
        if sys.platform == "win32":
            import ctypes
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            h = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
            if not h:
                return False
            try:
                exit_code = ctypes.c_ulong()
                if ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(exit_code)):
                    return exit_code.value == 259  # STILL_ACTIVE
                return True
            finally:
                ctypes.windll.kernel32.CloseHandle(h)
        os.kill(int(pid), 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except Exception:
        return False


def _acquire_account_concurrency_guard(
    session_dir: str,
    clean_id: str,
    enabled: bool = True,
) -> tuple[bool, str | None, str]:
    """
    「同時稼働ガード」: 同一PCでの二重起動や共有フォルダ経由の別PC同時ログインを防止する。
    """
    if not enabled:
        return True, None, ""

    if HAS_PORTABILITY and hasattr(account_portability, "is_profile_locked_or_open"):
        try:
            if account_portability.is_profile_locked_or_open(get_app_dir(), session_dir, clean_id):
                return False, None, "同一アカウントのプロファイルが別ブラウザ/別プロセスで使用中です"
        except Exception:
            pass

    os.makedirs(session_dir, exist_ok=True)
    guard_path = os.path.join(session_dir, "_xbot_active_guard.json")
    my_host = socket.gethostname()
    my_pid = os.getpid()
    now_ts = time.time()

    if os.path.exists(guard_path):
        try:
            with open(guard_path, "r", encoding="utf-8") as gf:
                old = json.load(gf)
            old_host = str(old.get("host") or "")
            old_pid = int(old.get("pid") or 0)
            old_ts = float(old.get("ts") or 0.0)
            age_sec = now_ts - old_ts
            if age_sec < 900:
                if old_host and old_host != my_host:
                    return False, None, f"別PC({old_host})で稼働中のロックを検知"
                if old_host == my_host and old_pid and old_pid != my_pid and _is_pid_running_local(old_pid):
                    return False, None, f"別プロセス(PID={old_pid})で同時稼働中"
        except Exception:
            pass

    try:
        with open(guard_path, "w", encoding="utf-8") as gf:
            json.dump({"pid": my_pid, "host": my_host, "ts": now_ts, "account": clean_id}, gf, ensure_ascii=False)
    except Exception:
        return True, None, ""
    return True, guard_path, ""


def _release_account_concurrency_guard(guard_path: str | None) -> None:
    if not guard_path:
        return
    try:
        if os.path.exists(guard_path):
            with open(guard_path, "r", encoding="utf-8") as gf:
                cur = json.load(gf)
            if int(cur.get("pid") or 0) == os.getpid() and str(cur.get("host") or "") == socket.gethostname():
                os.remove(guard_path)
    except Exception:
        try:
            if os.path.exists(guard_path):
                os.remove(guard_path)
        except Exception:
            pass


def _get_stealth_viewport(session_dir: str, stealth_env: bool = True) -> dict:
    if not stealth_env:
        return {"width": 1280, "height": 800}
    presets = [
        {"width": 1280, "height": 800},
        {"width": 1366, "height": 768},
        {"width": 1440, "height": 900},
        {"width": 1280, "height": 720},
    ]
    key = os.path.basename(os.path.normpath(session_dir or "default"))
    idx = sum(ord(ch) for ch in key) % len(presets)
    return presets[idx]


def _apply_stealth_context_init(ctx, stealth_env: bool = True) -> None:
    if not stealth_env or ctx is None:
        return
    try:
        ctx.add_init_script(
            "try { Object.defineProperty(navigator, 'webdriver', { get: () => undefined }); } catch (e) {}"
        )
    except Exception:
        pass


def perform_startup_warmup(page, clean_id: str, session_dir: str, enabled: bool = True, force: bool = False) -> None:
    """
    「起動時ウォームアップ」: アプリ（ブラウザ）起動・Xウィンドウ起動/アカウント切替直後に
    ホームタイムラインを実際に表示・読み込み待ちした上で人間のように閲覧・スクロールする。
    通常約5〜8秒、別PC移行ZIP再バインド直後は約10〜15秒実施する。
    """
    if not enabled or page is None or is_stop_requested():
        return

    ctx_obj = getattr(page, "context", None)
    if not force and _is_context_warmed(ctx_obj, page):
        return

    norm_sdir = os.path.abspath(session_dir) if session_dir else ""
    need_rebind = False
    if norm_sdir and norm_sdir in _RECENTLY_REBOUND_DIRS:
        need_rebind = True
        _RECENTLY_REBOUND_DIRS.discard(norm_sdir)
    if not need_rebind and HAS_PORTABILITY and hasattr(account_portability, "should_rebind_profile"):
        try:
            need_rebind, _ = account_portability.should_rebind_profile(session_dir)
        except Exception:
            need_rebind = False

    dur = random.uniform(10.0, 15.0) if need_rebind else random.uniform(5.0, 8.0)
    logger.info(
        f"🔥 [{clean_id}] 起動時ウォームアップを開始します（ホームタイムライン閲覧・約{dur:.1f}秒"
        f"{' / 移行直後長めモード' if need_rebind else ''}）..."
    )
    try:
        try:
            page.bring_to_front()
        except Exception:
            pass

        cur_url = str(getattr(page, "url", "") or "").lower()
        if "x.com/home" not in cur_url:
            page.goto("https://x.com/home", timeout=25000, wait_until="domcontentloaded")

        # タイムラインの投稿カードが実際に描画されるまで最大8秒待機（空の状態で空スクロールしないため）
        wait_start = time.time()
        wait_tl_deadline = wait_start + 8.0
        while time.time() < wait_tl_deadline:
            if is_stop_requested():
                return
            try:
                now_url = str(getattr(page, "url", "") or "").lower()
                if "/i/flow/login" in now_url or "/login" in now_url or "/account/access" in now_url:
                    logger.info(f"ℹ️ [{clean_id}] ログイン/確認画面のためウォームアップ閲覧を切り上げます。")
                    return
                if check_suspension_or_lock(page):
                    logger.info(f"ℹ️ [{clean_id}] アカウント確認画面のためウォームアップ閲覧を切り上げます。")
                    return
                if hasattr(page, "locator"):
                    tweet_loc = page.locator('article[data-testid="tweet"]').first
                    if tweet_loc.count() > 0 and tweet_loc.is_visible(timeout=250):
                        break
                    # 4秒経過後はカラム＋スクロール可能領域があれば閲覧開始可とする
                    if (time.time() - wait_start) >= 4.0:
                        col_loc = page.locator('[data-testid="primaryColumn"]').first
                        if col_loc.count() > 0 and col_loc.is_visible(timeout=250):
                            break
            except Exception:
                pass
            if interruptible_sleep(0.35):
                return

        # タイムライン内にカーソルを自然に置いてスクロール
        try:
            page.mouse.move(random.randint(360, 620), random.randint(250, 480), steps=random.randint(4, 7))
        except Exception:
            pass

        started_at = time.time()
        end_at = started_at + dur
        while time.time() < end_at:
            if is_stop_requested():
                return
            rem = end_at - time.time()
            if rem <= 0.15:
                break
            # 85%下スクロール、15%少し戻す（人間が投稿を読み返す動き）
            step_y = random.randint(240, 560) if random.random() < 0.85 else -random.randint(120, 240)
            prev_y = None
            try:
                if hasattr(page, "evaluate"):
                    prev_y = page.evaluate("() => window.scrollY || 0")
            except Exception:
                prev_y = None
            # 一気に飛ばさず数回に分けて滑らかにホイール操作
            ticks = random.randint(3, 5)
            chunk = int(step_y / ticks) or (40 if step_y > 0 else -40)
            for ti in range(ticks):
                if is_stop_requested():
                    return
                cur_chunk = step_y - chunk * (ticks - 1) if ti == ticks - 1 else chunk
                try:
                    page.mouse.wheel(0, cur_chunk)
                except Exception:
                    pass
                time.sleep(random.uniform(0.035, 0.075))
            # wheel がReactスクロールコンテナに届かない場合の保険
            try:
                if prev_y is not None and hasattr(page, "evaluate"):
                    cur_y = page.evaluate("() => window.scrollY || 0")
                    if cur_y == prev_y:
                        page.evaluate("(dy) => window.scrollBy({ top: dy, behavior: 'smooth' })", step_y)
            except Exception:
                pass

            if interruptible_sleep(min(random.uniform(1.1, 2.1), max(0.25, end_at - time.time()))):
                return

        _mark_context_warmed(ctx_obj, page)
        _STARTUP_WARMED_ACCOUNTS.add(clean_id)
        logger.info(f"✅ [{clean_id}] 起動時ウォームアップ完了（{time.time() - started_at:.1f}秒閲覧）")
    except Exception as warm_err:
        logger.warning(f"⚠️ [{clean_id}] 起動時ウォームアップ中に例外が発生したため継続します: {warm_err}")


def perform_idle_warmup_wait(page, wait_seconds: float, enabled: bool = True, handle: str = "") -> bool:
    """
    「待機中ウォームアップ」: 8秒以上の待機時に本来の待機枠内でタイムラインを自然閲覧する。
    追加の待ち時間は増やさず wait_seconds 以内で完了する。停止要求があれば True を返す。
    """
    total = max(0.0, float(wait_seconds))
    if total <= 0:
        return is_stop_requested()
    if not enabled or total < 8.0 or page is None:
        return interruptible_sleep(total)

    logger.info(f"☕ [{handle}] 待機中ウォームアップ実施（待機枠 {total:.1f}秒 内）")
    end_at = time.time() + total
    try:
        cur_url = str(getattr(page, "url", "") or "")
        if "x.com/home" not in cur_url:
            try:
                page.goto("https://x.com/home", timeout=15000, wait_until="domcontentloaded")
            except Exception:
                pass
        while time.time() < end_at:
            if is_stop_requested():
                return True
            rem = end_at - time.time()
            if rem <= 0.3:
                break
            try:
                delta = random.randint(180, 460) if random.random() < 0.85 else -random.randint(80, 200)
                page.mouse.wheel(0, delta)
            except Exception:
                pass
            if interruptible_sleep(min(random.uniform(1.8, 3.2), rem)):
                return True
    except Exception:
        rem = end_at - time.time()
        if rem > 0:
            return interruptible_sleep(rem)
    return is_stop_requested()


def _launch_browser_via_cdp_fallback(p, session_dir: str, stealth_env: bool = True):
    exe = _find_local_browser_exe()
    if not exe:
        raise RuntimeError("CDPフォールバック用の Chrome / Edge 実行ファイルが見つかりません。")
    port = _find_free_local_port()
    vp = _get_stealth_viewport(session_dir, stealth_env=stealth_env)
    cmd = [
        exe,
        f"--user-data-dir={session_dir}",
        f"--remote-debugging-port={port}",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-background-mode",
        f"--window-size={vp['width']},{vp['height']}",
    ]
    if stealth_env:
        cmd.append("--disable-blink-features=AutomationControlled")
        cmd.append("--enforce-webrtc-ip-handling-policy=disable_non_proxied_udp")
    cmd.append("about:blank")
    creationflags = 0
    if sys.platform == "win32":
        creationflags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
    proc = subprocess.Popen(
        cmd,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=creationflags,
    )
    deadline = time.time() + 12
    cdp_ready = False
    while time.time() < deadline:
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/version", timeout=1.0) as resp:
                if resp.status == 200:
                    cdp_ready = True
                    break
        except Exception:
            time.sleep(0.35)
    if not cdp_ready:
        try:
            proc.terminate()
        except Exception:
            pass
        raise RuntimeError(f"X用ブラウザのCDPポート({port})待機がタイムアウトしました。")
    browser = p.chromium.connect_over_cdp(f"http://127.0.0.1:{port}")
    ctx = browser.contexts[0] if browser.contexts else browser.new_context(viewport=vp)
    _apply_stealth_context_init(ctx, stealth_env=stealth_env)
    logger.info("🌐 [ブラウザ起動] 直接起動モード (CDP) で X用ウィンドウを開きました。")
    return _CdpContextProxy(browser, ctx, proc)


def launch_browser_safely(p, session_dir, show_browser: bool = True, stealth_env: bool = True):
    if HAS_PORTABILITY:
        try:
            account_portability.prepare_profile_before_launch(session_dir, logger=logger)
        except Exception as reb_pre_err:
            logger.warning(f"⚠️ [ポータブル移行準備エラー] {reb_pre_err}")
    _cleanup_stale_session_locks(session_dir, force_kill=False)
    vp = _get_stealth_viewport(session_dir, stealth_env=stealth_env)
    args = [
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-background-mode",
    ]
    if stealth_env:
        args.append("--disable-blink-features=AutomationControlled")
        args.append("--enforce-webrtc-ip-handling-policy=disable_non_proxied_udp")
    kwargs = {
        "user_data_dir": session_dir,
        "headless": not bool(show_browser),
        "timeout": 12000,
        "viewport": vp,
        "args": args,
    }
    if stealth_env:
        kwargs["timezone_id"] = "Asia/Tokyo"
        kwargs["locale"] = "ja-JP"
    cleaned_force = False
    for ch_label, ch_kwargs in [
        ("Google Chrome", {"channel": "chrome"}),
        ("Microsoft Edge", {"channel": "msedge"}),
        ("標準 Chromium", {}),
    ]:
        ctx = None
        try:
            ctx = p.chromium.launch_persistent_context(**kwargs, **ch_kwargs)
            if _is_context_alive(ctx):
                _apply_stealth_context_init(ctx, stealth_env=stealth_env)
                logger.info(
                    f"🌐 [ブラウザ起動] {ch_label} を使用します"
                    f"（画面={'表示' if show_browser else '非表示'} / ステルス={'ON' if stealth_env else 'OFF'}）。"
                )
                if HAS_PORTABILITY:
                    try:
                        was_reb, _ = account_portability.complete_profile_rebind_if_needed(ctx, session_dir, logger=logger)
                        if was_reb and session_dir:
                            _RECENTLY_REBOUND_DIRS.add(os.path.abspath(session_dir))
                    except Exception as reb_err:
                        logger.warning(f"⚠️ [DPAPI再バインド警告] {reb_err}")
                return ctx
            logger.warning(f"⚠️ [ブラウザ起動] {ch_label} が起動直後に終了したため別方式へ切り替えます。")
            try:
                ctx.close()
            except Exception:
                pass
        except Exception as e:
            logger.warning(f"⚠️ [ブラウザ起動] {ch_label} 起動失敗: {e}")
        if not cleaned_force:
            _cleanup_stale_session_locks(session_dir, force_kill=True)
            cleaned_force = True

    ctx = _launch_browser_via_cdp_fallback(p, session_dir, stealth_env=stealth_env)
    if HAS_PORTABILITY:
        try:
            was_reb, _ = account_portability.complete_profile_rebind_if_needed(ctx, session_dir, logger=logger)
            if was_reb and session_dir:
                _RECENTLY_REBOUND_DIRS.add(os.path.abspath(session_dir))
        except Exception as reb_err:
            logger.warning(f"⚠️ [DPAPI再バインド警告] {reb_err}")
    return ctx


def _has_cmd_special_chars(p: str) -> bool:
    if not isinstance(p, str):
        return False
    return any(ch in p for ch in ("(", ")", "&", "^", " "))


def _to_short_path(path_str: str) -> str:
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(1024)
        ret = ctypes.windll.kernel32.GetShortPathNameW(path_str, buf, 1024)
        if ret and buf.value:
            return buf.value
    except Exception:
        pass
    return path_str


def _ensure_clean_driver_junction(real_driver_dir: str) -> str | None:
    if not os.path.isdir(real_driver_dir):
        return None

    candidate_parents = [
        os.environ.get("LOCALAPPDATA", ""),
        tempfile.gettempdir(),
        os.environ.get("PUBLIC", r"C:\Users\Public"),
        r"C:\ProgramData",
    ]
    for parent in candidate_parents:
        if not parent or not os.path.isdir(parent):
            continue
        if _has_cmd_special_chars(parent):
            continue
        junction_path = os.path.join(parent, "x_bot_pw_driver")
        try:
            if os.path.exists(junction_path):
                try:
                    same_target = (
                        os.path.realpath(junction_path).lower() == os.path.realpath(real_driver_dir).lower()
                    )
                    if same_target:
                        return junction_path
                except Exception:
                    pass
                subprocess.run(
                    ["cmd", "/c", "rmdir", junction_path],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )

            if not os.path.exists(junction_path):
                res = subprocess.run(
                    ["cmd", "/c", "mklink", "/J", junction_path, real_driver_dir],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
                if res.returncode == 0 and os.path.isdir(junction_path):
                    return junction_path
        except Exception:
            continue
    return None


def _build_clean_cmd_wrapper(cmd_path: str) -> str:
    short_p = _to_short_path(cmd_path)
    if not _has_cmd_special_chars(short_p):
        return short_p

    driver_dir = os.path.dirname(cmd_path)
    node_exe = os.path.join(driver_dir, "node.exe")
    cli_js = os.path.join(driver_dir, "package", "cli.js")

    candidate_dirs = [
        tempfile.gettempdir(),
        os.environ.get("PUBLIC", r"C:\Users\Public"),
        r"C:\ProgramData",
    ]
    for cdir in candidate_dirs:
        if not cdir or not os.path.isdir(cdir):
            continue
        wrapper_path = os.path.join(cdir, "x_bot_pw_driver.cmd")
        if _has_cmd_special_chars(wrapper_path):
            continue
        try:
            if os.path.isfile(node_exe) and os.path.isfile(cli_js):
                body = (
                    "@echo off\r\n"
                    'if "%~nx1"=="cli.js" goto has_cli\r\n'
                    f'"{node_exe}" "{cli_js}" %*\r\n'
                    "exit /b %ERRORLEVEL%\r\n"
                    ":has_cli\r\n"
                    f'"{node_exe}" %*\r\n'
                    "exit /b %ERRORLEVEL%\r\n"
                )
            else:
                body = f'@echo off\r\ncall "{cmd_path}" %*\r\n'
            try:
                with open(wrapper_path, "w", encoding="mbcs") as wf:
                    wf.write(body)
            except Exception:
                with open(wrapper_path, "w", encoding="utf-8") as wf:
                    wf.write("@echo off\r\nchcp 65001 >nul\r\n" + body.replace("@echo off\r\n", "", 1))
            return wrapper_path
        except Exception:
            continue
    return cmd_path


def fix_playwright_windows_driver():
    if sys.platform != "win32":
        return

    try:
        import importlib
        for mod_path in (
            "playwright._impl._driver",
            "playwright._impl._transport",
            "playwright.sync_api._context_manager",
            "playwright.async_api._context_manager",
        ):
            try:
                importlib.import_module(mod_path)
            except Exception:
                pass

        import playwright._impl._driver as pw_driver
        orig_compute = pw_driver.compute_driver_executable

        raw_res = orig_compute()
        logger.info(f"🔍 Playwright検出ドライバ: {raw_res}")

        first_item = raw_res[0] if isinstance(raw_res, tuple) and raw_res else raw_res
        clean_driver_dir = None
        if isinstance(first_item, str) and _has_cmd_special_chars(first_item):
            real_driver_dir = os.path.dirname(first_item)
            clean_driver_dir = _ensure_clean_driver_junction(real_driver_dir)
            if clean_driver_dir:
                logger.info(f"🔧 Playwrightクリーンパス作成: {clean_driver_dir}")

        def _rewrite_path(p: str) -> str:
            if not isinstance(p, str):
                return p
            if clean_driver_dir:
                real_driver_dir = os.path.dirname(first_item)
                try:
                    rel = os.path.relpath(p, real_driver_dir)
                    if not rel.startswith(".."):
                        candidate = os.path.join(clean_driver_dir, rel)
                        if os.path.exists(candidate):
                            return candidate
                except Exception:
                    pass
            if p.lower().endswith((".cmd", ".bat")) and _has_cmd_special_chars(p):
                return _build_clean_cmd_wrapper(p)
            return p

        def _safe_compute_driver_executable():
            res = orig_compute()
            if isinstance(res, tuple):
                return tuple(_rewrite_path(x) for x in res)
            if isinstance(res, str):
                return _rewrite_path(res)
            return res

        patched_count = 0
        for mod_name, mod in list(sys.modules.items()):
            if mod_name.startswith("playwright") and mod is not None:
                if hasattr(mod, "compute_driver_executable"):
                    setattr(mod, "compute_driver_executable", _safe_compute_driver_executable)
                    patched_count += 1
        logger.info(f"🔧 Playwrightドライバ補正完了 ({patched_count} モジュール適用)")

        if not getattr(asyncio.create_subprocess_exec, "_xbot_patched", False):
            orig_cse = asyncio.create_subprocess_exec

            async def _safe_create_subprocess_exec(program, *args, **kwargs):
                if isinstance(program, str) and _has_cmd_special_chars(program):
                    new_prog = _rewrite_path(program)
                    if new_prog != program:
                        logger.info(f"🔧 サブプロセス経路補正: {os.path.basename(program)} -> {new_prog}")
                        program = new_prog
                new_args = tuple(_rewrite_path(a) if isinstance(a, str) else a for a in args)
                return await orig_cse(program, *new_args, **kwargs)

            _safe_create_subprocess_exec._xbot_patched = True
            asyncio.create_subprocess_exec = _safe_create_subprocess_exec

    except Exception as e:
        logger.warning(f"⚠️ Playwrightドライバパス補正エラー: {e}")


def get_pid_file() -> str:
    return os.path.join(get_app_dir(), "bot_running.pid")


def get_stop_flag_file() -> str:
    return os.path.join(get_app_dir(), "stop_bot.flag")


def get_active_profile_file() -> str:
    return os.path.join(get_app_dir(), "bot_active_profile.txt")


def set_active_bot_profile(profile_name: str | None) -> None:
    path = get_active_profile_file()
    try:
        if profile_name:
            with open(path, "w", encoding="utf-8") as f:
                f.write(sanitize_filename_part(profile_name))
        else:
            if os.path.exists(path):
                os.remove(path)
    except Exception:
        pass


def get_status_file() -> str:
    return os.path.join(get_app_dir(), "bot_status.json")


def write_bot_status(current_account: str = "", current_theme: str = "", next_post_times: dict | None = None) -> None:
    try:
        serialized_next = {}
        if next_post_times:
            for (cid, sname), dt_val in next_post_times.items():
                serialized_next[f"{cid}|{sname}"] = dt_val.strftime("%Y-%m-%d %H:%M:%S")
        payload = {
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "current_account": current_account,
            "current_theme": current_theme,
            "next_post_times": serialized_next,
        }
        with open(get_status_file(), "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def is_stop_requested() -> bool:
    return os.path.exists(get_stop_flag_file())


def interruptible_sleep(total_seconds: float) -> bool:
    """停止フラグを0.5秒ごとに監視しながら待機する。停止要求があれば True を返す"""
    end_at = time.time() + max(0.0, float(total_seconds))
    while time.time() < end_at:
        if is_stop_requested():
            return True
        time.sleep(min(0.5, max(0.05, end_at - time.time())))
    return is_stop_requested()


def safe_run():
    logger.info("==================================================")
    logger.info("★ X 自動操縦ボット起動 (テーマ別シート管理＆投稿時間フィルタ対応版)")
    logger.info("★ テーマ別管理: Excelの各シート(タブ)を独立テーマとして運用")
    logger.info("★ 投稿時間フィルタ: 時間外ポストは即スキップして次の投稿へ進みます")
    logger.info("★ 案3: 画像クールダウン（同一垢30日 / 他垢7日共有ロック）")
    logger.info("★ 1窓交代ローテーション ＆ 画像・動画通信ブロック(メモリ60%カット)")
    logger.info("★ 凍結対策: 凍結検知時にメモリから即座に永久排除 ＆ 再起動不要で継続！")
    logger.info(f"★ 登録済みブラックリスト除外アカウント数: {len(BLACKLISTED_ACCOUNTS)} 件")
    logger.info("==================================================")

    pid_path = get_pid_file()
    stop_flag_path = get_stop_flag_file()
    try:
        if os.path.exists(stop_flag_path):
            os.remove(stop_flag_path)
        with open(pid_path, "w", encoding="utf-8") as pf:
            pf.write(str(os.getpid()))
    except Exception:
        pass

    next_post_times = {}  # key: (clean_id, sheet_name)
    fix_playwright_windows_driver()

    try:
        with sync_playwright() as p:
            while not is_stop_requested():
                BLACKLISTED_ACCOUNTS.clear()
                load_blacklist()
                accounts = load_accounts()
                if not accounts:
                    write_bot_status("", "", next_post_times)
                    logger.warning("運用可能な健全アカウントが見つかりません（全アカウント停止中または未登録）。30秒後に再確認します。")
                    if interruptible_sleep(30):
                        break
                    continue

                worked_in_this_cycle = False

                for acc in accounts:
                    if is_stop_requested():
                        break

                    handle, clean_id = acc["handle"], acc["clean_id"]
                    excel_path = acc.get("excel_path")
                    if clean_id in BLACKLISTED_ACCOUNTS or not excel_path:
                        continue

                    switch_account_log(clean_id)
                    account_suspended = False
                    try:
                        if process_due_auto_deletions(p, acc):
                            worked_in_this_cycle = True

                        now = datetime.now()
                        themes = load_theme_sheets(excel_path, handle=handle, now_dt=now)

                        for theme in themes:
                            if is_stop_requested():
                                break
                            if clean_id in BLACKLISTED_ACCOUNTS:
                                account_suspended = True
                                break

                            sheet_name = theme["sheet_name"]
                            st = theme["settings"]
                            layout = theme["layout"]

                            if not st["enabled"]:
                                continue
                            if not is_today_allowed(st["weekdays"], now_dt=now):
                                continue
                            if not is_time_in_ranges(st["time_range"], now_dt=now):
                                continue

                            schedule_key = (clean_id, sheet_name)
                            if schedule_key in next_post_times and datetime.now() < next_post_times[schedule_key]:
                                continue

                            eligible = theme["eligible_tweets"]
                            is_ai_theme = bool(theme.get("is_ai"))
                            # 固定テーマの全ポストが投稿済みの場合のみステータスをリセット
                            if (not is_ai_theme) and theme["unposted_count"] == 0 and theme["total_count"] > 0:
                                reset_all_tweets_status(
                                    excel_path, sheet_name,
                                    layout["header_row"], layout["text_col"], layout["status_col"], layout["date_col"]
                                )
                                reloaded = load_theme_sheets(excel_path, handle=handle, now_dt=datetime.now())
                                matched = next((t for t in reloaded if t["sheet_name"] == sheet_name), None)
                                eligible = matched["eligible_tweets"] if matched else []
                            elif not eligible and theme["skipped_by_time_count"] > 0:
                                logger.info(
                                    f"⏭️ [{handle}] テーマ「{sheet_name}」: 未投稿 {theme['skipped_by_time_count']} 件は指定投稿時間外のため即スキップします。"
                                )
                                continue

                            if not eligible:
                                continue

                            if is_stop_requested():
                                break

                            db_skip_enabled = (
                                str(st.get("ai_skip_db_enabled", "0")).strip().lower()
                                not in ("0", "off", "false", "無効", "no")
                            )
                            excluded_db_themes: set[str] | None = None
                            if is_ai_theme and HAS_AI_ENGINE and db_skip_enabled and hasattr(ai_post_engine, "get_skipped_themes_set"):
                                excluded_db_themes = ai_post_engine.get_skipped_themes_set(
                                    clean_id, sheet_name=sheet_name, app_dir=get_app_dir()
                                )
                                if excluded_db_themes:
                                    filtered_eligible = [
                                        it for it in eligible
                                        if re.sub(r"\s+", " ", normalize_text(it.get("raw_text", "")).lower()) not in excluded_db_themes
                                    ]
                                    if filtered_eligible:
                                        eligible = filtered_eligible
                                    elif any(ai_post_engine.is_explicit_theme_row(it.get("raw_text", "")) for it in eligible):
                                        logger.info(f"🗄️ [{handle} / {sheet_name}] スキップDB登録済みのため今回の全行テーマを除外しました。")
                                        continue

                            target_tweet = _pick_target_tweet({"settings": st, "eligible_tweets": eligible})
                            selected_box_theme = ""
                            box_theme_src = ""
                            theme_state_key = f"{clean_id}::{sheet_name}"
                            if is_ai_theme and HAS_AI_ENGINE and not ai_post_engine.is_explicit_theme_row(target_tweet.get("raw_text", "")):
                                _tb = str(st.get("ai_post_theme") or "").strip()
                                _cb = str(st.get("ai_post_conditions") or "").strip()
                                if ai_post_engine.extract_theme_candidates(_tb):
                                    box_theme_src = _tb
                                elif ai_post_engine.extract_theme_candidates(_cb):
                                    box_theme_src = _cb
                                if box_theme_src:
                                    selected_box_theme, box_idx, box_total, nxt_box_theme = ai_post_engine.get_next_ai_theme_from_box(
                                        box_theme_src,
                                        state_key=theme_state_key,
                                        app_dir=get_app_dir(),
                                        advance=False,
                                        excluded_themes=excluded_db_themes,
                                    )
                                    if not selected_box_theme and excluded_db_themes:
                                        logger.info(f"🗄️ [{handle} / {sheet_name}] スキップDB登録済みのため全テーマ除外（投稿なし）。")
                                        continue
                                    cur_sum = ai_post_engine.format_theme_item_summary(selected_box_theme)
                                    nxt_sum = ai_post_engine.format_theme_item_summary(nxt_box_theme)
                                    nxt_idx = (box_idx % box_total) + 1
                                    cur_slot = ai_post_engine.get_theme_slot_label(box_theme_src, box_idx - 1)
                                    nxt_slot = ai_post_engine.get_theme_slot_label(box_theme_src, nxt_idx - 1)
                                    cur_slot_s = f" {cur_slot}" if cur_slot else ""
                                    nxt_slot_s = f" {nxt_slot}" if nxt_slot else ""
                                    logger.info(f"🎯 [{handle}] シート「{sheet_name}」 今のテーマ -> [{box_idx}/{box_total}{cur_slot_s}] {cur_sum}")
                                    logger.info(f"⏭️ [{handle}] シート「{sheet_name}」 次のテーマ -> [{nxt_idx}/{box_total}{nxt_slot_s}] {nxt_sum}")
                            if not selected_box_theme:
                                _log_current_and_next_theme(handle, sheet_name, theme, target_tweet)

                            selected_hashtag = ""
                            hashtag_state_key = f"{clean_id}::{sheet_name}"
                            if is_ai_theme:
                                if not HAS_AI_ENGINE:
                                    logger.error(f"❌ [{handle}] AIエンジンモジュール(ai_post_engine.py)が読み込めません。")
                                    continue
                                raw_hashtags = st.get("ai_hashtags", "")
                                if raw_hashtags:
                                    selected_hashtag, tag_idx, tag_total, nxt_tag = ai_post_engine.get_next_ai_hashtag(
                                        raw_hashtags,
                                        state_key=hashtag_state_key,
                                        app_dir=get_app_dir(),
                                        advance=False,
                                    )
                                    if selected_hashtag:
                                        logger.info(
                                            f"🏷️ [{handle} / {sheet_name}] 今回のハッシュタグ -> {selected_hashtag} "
                                            f"({tag_idx}/{tag_total}件目 / 次回: {nxt_tag})"
                                        )
                                prompt_src = replace_dynamic_tags(expand_spintax(target_tweet["raw_text"]))
                                try:
                                    write_bot_status(clean_id, f"{sheet_name}(AI生成中)", next_post_times)
                                    generated_txt, used_eng = ai_post_engine.generate_ai_post(
                                        prompt_instruction=prompt_src,
                                        ai_settings=st,
                                        account_name=acc.get("name") or handle,
                                        clean_id=clean_id,
                                        app_dir=get_app_dir(),
                                        logger=logger,
                                        selected_hashtag=selected_hashtag,
                                        sheet_name=sheet_name,
                                        selected_theme_item=selected_box_theme or None,
                                    )
                                    target_text = replace_dynamic_tags(generated_txt)
                                    if not target_text.strip() or ai_post_engine.is_ai_refusal_response(target_text):
                                        raise ai_post_engine.AIRefusalError(
                                            f"生成拒否/スキップ出力のため投稿を中止しました: {target_text[:60]}",
                                            engine=used_eng,
                                            output_preview=target_text,
                                        )
                                    if ai_post_engine.is_search_or_loading_output(target_text):
                                        raise ai_post_engine.AISkipError(
                                            f"AIがWeb検索・生成中の状態のためXへの投稿を中止しました: {target_text[:60]}",
                                            reason="search_loading",
                                            engine=used_eng,
                                            output_preview=target_text,
                                        )
                                    if selected_hashtag:
                                        target_text = ai_post_engine.apply_hashtag_to_post(target_text, selected_hashtag)
                                    ng_check_on = str(st.get("ai_ng_check_enabled", "1")).strip().lower() not in ("0", "off", "false", "無効", "no")
                                    ng_words_spec = str(st.get("ai_ng_words") or "").strip() if ng_check_on else ""
                                    if ng_words_spec:
                                        matched_ngs = ai_post_engine.find_ng_words_in_text(target_text, ng_words_spec)
                                        if matched_ngs:
                                            raise ai_post_engine.AINGWordError(
                                                f"AI出力文章にNG語句が含まれたためスキップしました ({', '.join(matched_ngs)}): {target_text[:60]}",
                                                matched_ng_words=matched_ngs,
                                                engine=used_eng,
                                                output_preview=target_text,
                                            )
                                    logger.info(f"✨ [{handle}] AI生成完了 ({used_eng}): {target_text[:45]}...")
                                except Exception as ai_err:
                                    logger.warning(f"⏭️ [{handle}] テーマ「{sheet_name}」AI生成スキップ/失敗: {ai_err}")
                                    if is_stop_requested():
                                        break
                                    db_enabled = str(st.get("ai_skip_db_enabled", "0")).strip().lower() not in ("0", "off", "false", "無効", "no")
                                    if db_enabled:
                                        skip_reason = getattr(ai_err, "reason", "generation_failed")
                                        skip_eng = getattr(ai_err, "engine", "")
                                        skip_ngs = getattr(ai_err, "matched_ng_words", None)
                                        skip_prev = getattr(ai_err, "output_preview", "")
                                        theme_lbl = selected_box_theme or str(target_tweet.get("raw_text") or "")[:60]
                                        ai_post_engine.save_ai_skip_db_entry(
                                            clean_id=clean_id,
                                            reason=skip_reason,
                                            engine=skip_eng,
                                            sheet_name=sheet_name,
                                            theme_label=theme_lbl,
                                            matched_ng_words=skip_ngs,
                                            output_preview=skip_prev,
                                            detail=str(ai_err),
                                            app_dir=get_app_dir(),
                                        )
                                        if selected_box_theme and box_theme_src and HAS_AI_ENGINE:
                                            ai_post_engine.advance_ai_theme_from_box(
                                                box_theme_src,
                                                state_key=theme_state_key,
                                                app_dir=get_app_dir(),
                                                excluded_themes=excluded_db_themes,
                                            )
                                        logger.info(f"🗄️ [{handle}] スキップ履歴DBへ記録し次回以降の巡回対象から除外しました (reason={skip_reason})")
                                    if st.get("ai_skip_wait_min") is not None or st.get("ai_skip_wait_max") is not None:
                                        s_min, _ = parse_skip_wait_seconds(st.get("ai_skip_wait_min", "0"))
                                        s_max, _ = parse_skip_wait_seconds(st.get("ai_skip_wait_max", str(st.get("ai_skip_wait_min", "0"))))
                                        if s_max < s_min:
                                            s_max = s_min
                                    else:
                                        s_min, s_max = parse_skip_wait_seconds(st.get("ai_skip_wait_range", "0"))
                                    skip_wait = random.randint(min(s_min, s_max), max(s_min, s_max)) if s_min < s_max else s_min
                                    next_post_times[schedule_key] = datetime.now() + timedelta(seconds=skip_wait)
                                    write_bot_status("", "", next_post_times)
                                    if skip_wait <= 0:
                                        logger.info(f"⏳ [{handle} / {sheet_name}] スキップ時待機: 0秒（待機なしで即次へ）")
                                    else:
                                        logger.info(
                                            f"⏳ [{handle} / {sheet_name}] スキップ時待機: {next_post_times[schedule_key].strftime('%H:%M:%S')} "
                                            f"({skip_wait // 60}分 {skip_wait % 60}秒 後)"
                                        )
                                    worked_in_this_cycle = True
                                    continue
                                if is_stop_requested():
                                    break
                            else:
                                target_text = replace_dynamic_tags(expand_spintax(target_tweet["raw_text"]))

                            target_img = resolve_image_path(target_tweet["raw_img"], handle=handle)

                            img_label = f" (画像: {os.path.basename(target_img)})" if target_img else " (画像なし)"
                            pt_label = f" [指定時間: {target_tweet['post_time']}]" if target_tweet["post_time"] else " [指定時間: なし]"
                            row_lbl = f"行{target_tweet['row']}" if target_tweet.get("row") else "メモ指示"
                            logger.info("\n--------------------------------------------------")
                            logger.info(f"🔄 [{handle}] {'🤖AI ' if is_ai_theme else ''}テーマ「{sheet_name}」{row_lbl}{pt_label}{img_label}")
                            logger.info(f"📝 {target_text[:40]}...")
                            logger.info("--------------------------------------------------")

                            session_dir = resolve_session_dir(handle)
                            logger.info(f"📂 プロファイル参照先: {session_dir}")

                            acc_rt_cfg, _ = load_account_runtime_settings(excel_path)
                            show_browser_flag = bool(acc_rt_cfg.get("show_browser", 1))
                            stealth_env_flag = bool(acc_rt_cfg.get("stealth_env", 1))
                            concurrent_guard_flag = bool(acc_rt_cfg.get("concurrent_guard", 1))
                            startup_warmup_flag = bool(acc_rt_cfg.get("startup_warmup", 1))
                            idle_warmup_flag = bool(acc_rt_cfg.get("idle_warmup", 1))

                            guard_ok, guard_lock_path, guard_msg = _acquire_account_concurrency_guard(
                                session_dir, clean_id, enabled=concurrent_guard_flag
                            )
                            if not guard_ok:
                                logger.warning(f"🛡️ [{handle}] 同時稼働ガード発動: {guard_msg} → 二重ログイン/ログアウト防止のためスキップします。")
                                worked_in_this_cycle = True
                                continue

                            context, page, is_suspended, suspension_reason = None, None, False, ""
                            set_active_bot_profile(clean_id)
                            write_bot_status(clean_id, sheet_name, next_post_times)
                            post_meta: dict = {}
                            idle_wait_done = False
                            post_cooldown_sec = random.uniform(8.0, 12.0) if idle_warmup_flag else random.uniform(5.0, 10.0)
                            try:
                                context = launch_browser_safely(
                                    p,
                                    session_dir,
                                    show_browser=show_browser_flag,
                                    stealth_env=stealth_env_flag,
                                )
                                page = context.pages[0] if len(context.pages) > 0 else context.new_page()
                                apply_media_blocking(page)

                                if acc.get("auth_token"):
                                    context.add_cookies([{"name": "auth_token", "value": acc["auth_token"], "domain": ".x.com", "path": "/"}])

                                perform_startup_warmup(page, clean_id, session_dir, enabled=startup_warmup_flag)

                                if is_stop_requested():
                                    break

                                res = post_tweet_with_smart_retry(page, target_text, target_img, account_name=clean_id, out_meta=post_meta)
                                if res == "aborted" or is_stop_requested():
                                    logger.info(f"🛑 [{handle}] 停止指示により投稿処理を中断しました（Excelステータスは未投稿のまま維持）。")
                                    break
                                elif res.startswith("suspended:"):
                                    is_suspended, suspension_reason = True, res.replace("suspended:", "")
                                elif res == "success":
                                    if target_img:
                                        record_image_usage(target_img, handle)
                                    if is_ai_theme:
                                        update_excel_status(
                                            excel_path, sheet_name,
                                            target_tweet.get("row"), target_tweet["status_col"], target_tweet["date_col"],
                                            "有効"
                                        )
                                        if selected_hashtag and HAS_AI_ENGINE:
                                            ai_post_engine.advance_ai_hashtag(
                                                st.get("ai_hashtags", ""),
                                                state_key=hashtag_state_key,
                                                app_dir=get_app_dir(),
                                            )
                                        if selected_box_theme and box_theme_src and HAS_AI_ENGINE:
                                            ai_post_engine.advance_ai_theme_from_box(
                                                box_theme_src,
                                                state_key=theme_state_key,
                                                app_dir=get_app_dir(),
                                                excluded_themes=excluded_db_themes,
                                            )
                                    else:
                                        update_excel_status(
                                            excel_path, sheet_name,
                                            target_tweet["row"], target_tweet["status_col"], target_tweet["date_col"],
                                            "posted"
                                        )
                                    if HAS_PORTABILITY:
                                        try:
                                            account_portability.save_portable_session_from_context(
                                                context, page, session_dir,
                                                check_suspension_fn=check_suspension_or_lock,
                                                logger=logger,
                                            )
                                        except Exception as ps_err:
                                            logger.warning(f"⚠️ [ポータブルセッション保存警告] {ps_err}")

                                    # 自動ポスト削除判定（即時実行 or キュー予約）
                                    should_del, del_delay, del_max_cnt = resolve_post_delete_rule(
                                        excel_path,
                                        is_ai=is_ai_theme,
                                        row_delete_time=target_tweet.get("delete_time", ""),
                                    )
                                    if should_del:
                                        del_entry = enqueue_auto_delete(
                                            clean_id=clean_id,
                                            handle=handle,
                                            post_url=post_meta.get("post_url", ""),
                                            post_text=post_meta.get("posted_text", target_text),
                                            kind="ai" if is_ai_theme else "fixed",
                                            delay_sec=del_delay,
                                            max_count=del_max_cnt,
                                            tweet_id=post_meta.get("tweet_id", ""),
                                        )
                                        logger.info(f"🗑️ [{handle}] 自動ポスト削除を予約しました ({del_delay}秒後 / URL={post_meta.get('post_url') or '本文検索'})")
                                        if del_delay <= 20:
                                            if not perform_idle_warmup_wait(page, del_delay, enabled=idle_warmup_flag, handle=handle):
                                                ok_d, msg_d = delete_x_post_with_wait(page, del_entry, handle, clean_id)
                                                if ok_d:
                                                    _mark_auto_delete_entry(del_entry["id"], "deleted")
                                                else:
                                                    logger.warning(f"⏳ [{handle}] 即時自動削除を再試行キューへ残します: {msg_d}")
                                    if idle_warmup_flag and not is_stop_requested():
                                        if perform_idle_warmup_wait(page, post_cooldown_sec, enabled=True, handle=handle):
                                            break
                                        idle_wait_done = True
                                else:
                                    if not is_ai_theme:
                                        update_excel_status(
                                            excel_path, sheet_name,
                                            target_tweet["row"], target_tweet["status_col"], target_tweet["date_col"],
                                            "skipped"
                                        )
                            except Exception as loop_e:
                                logger.error(f"[{handle}] ({sheet_name}) エラー: {loop_e}")
                                save_account_screenshot(page, clean_id, "loop_error")
                            finally:
                                if context:
                                    try:
                                        context.close()
                                        logger.info(f"🧹 [{handle}] の自動投稿用ブラウザを安全に終了しました。")
                                    except Exception:
                                        pass
                                _release_account_concurrency_guard(guard_lock_path)
                                set_active_bot_profile(None)

                            if is_suspended:
                                logger.critical(f"🚨 [{handle}] の凍結検知（原因: {suspension_reason}）")
                                blacklist_and_remove_account(handle, reason=suspension_reason)
                                for k in [key for key in next_post_times if key[0] == clean_id]:
                                    del next_post_times[k]
                                write_bot_status("", "", next_post_times)
                                logger.info("⚡ 再起動せず即時排除しました。残りのアカウントで継続します。")
                                if interruptible_sleep(2):
                                    break
                                account_suspended = True
                                break

                            t_min = min(st["min_interval"], st["max_interval"])
                            t_max = max(st["min_interval"], st["max_interval"])
                            wait_sec = random.randint(t_min, t_max) if t_min < t_max else t_min
                            next_post_times[schedule_key] = datetime.now() + timedelta(seconds=wait_sec)
                            write_bot_status("", "", next_post_times)

                            logger.info(
                                f"⏳ [{handle} / {sheet_name}] 次回: {next_post_times[schedule_key].strftime('%H:%M:%S')} "
                                f"({wait_sec // 60}分 {wait_sec % 60}秒 後)"
                            )
                            worked_in_this_cycle = True
                            if not idle_wait_done and interruptible_sleep(post_cooldown_sec):
                                break
                    finally:
                        switch_account_log(None)

                    if account_suspended:
                        worked_in_this_cycle = True
                        continue

                if is_stop_requested():
                    break
                if not worked_in_this_cycle:
                    write_bot_status("", "", next_post_times)
                    if interruptible_sleep(15):
                        break

        if is_stop_requested():
            logger.info("🛑 停止指示を検知したため、ボットを安全に停止しました。")
    finally:
        write_bot_status("", "", next_post_times)
        for fp in (pid_path, stop_flag_path, get_active_profile_file()):
            try:
                if os.path.exists(fp):
                    os.remove(fp)
            except Exception:
                pass


def run_single_test(target_account: str, target_theme: str = ""):
    """GUIからの指定アカウント1件テスト投稿モード"""
    clean_target = sanitize_filename_part(target_account).lower()
    logger.info("==================================================")
    logger.info(f"⚡ 1件テスト投稿モード起動: 対象={clean_target}" + (f" / テーマ={target_theme}" if target_theme else ""))
    logger.info("==================================================")

    accounts = load_accounts(include_paused=True)
    acc = next((a for a in accounts if a["clean_id"].lower() == clean_target), None)
    if not acc:
        logger.error(f"❌ 対象アカウント「{clean_target}」が アカウント情報.xlsx に見つかりません（ブラックリスト除外済みの可能性あり）。")
        return

    excel_path = acc.get("excel_path")
    if not excel_path:
        logger.error(f"❌ [{acc['handle']}] に対応する Excel ファイルが見つかりません。")
        return

    pid_path = get_pid_file()
    stop_flag_path = get_stop_flag_file()
    try:
        if os.path.exists(stop_flag_path):
            os.remove(stop_flag_path)
        with open(pid_path, "w", encoding="utf-8") as pf:
            pf.write(str(os.getpid()))
    except Exception:
        pass

    fix_playwright_windows_driver()
    switch_account_log(acc["clean_id"])
    try:
        now = datetime.now()
        themes = load_theme_sheets(excel_path, handle=acc["handle"], now_dt=now)
        if target_theme:
            themes = [t for t in themes if t["sheet_name"] == target_theme]

        chosen_theme = None
        chosen_tweet = None
        for t in themes:
            if t["eligible_tweets"]:
                chosen_theme = t
                chosen_tweet = _pick_target_tweet(t)
                break

        if not chosen_theme or not chosen_tweet:
            logger.warning(f"⚠️ [{acc['handle']}] テスト投稿可能な未投稿ポストがありません（投稿時間外または全件投稿済み）。")
            return

        db_skip_test_on = (
            str(chosen_theme["settings"].get("ai_skip_db_enabled", "0")).strip().lower()
            not in ("0", "off", "false", "無効", "no")
        )
        excluded_test_themes: set[str] | None = None
        if chosen_theme.get("is_ai") and HAS_AI_ENGINE and db_skip_test_on and hasattr(ai_post_engine, "get_skipped_themes_set"):
            excluded_test_themes = ai_post_engine.get_skipped_themes_set(
                acc["clean_id"], sheet_name=chosen_theme["sheet_name"], app_dir=get_app_dir()
            )

        selected_box_theme = ""
        box_theme_src = ""
        theme_state_key = f"{acc['clean_id']}::{chosen_theme['sheet_name']}"
        if chosen_theme.get("is_ai") and HAS_AI_ENGINE and not ai_post_engine.is_explicit_theme_row(chosen_tweet.get("raw_text", "")):
            _tb = str(chosen_theme["settings"].get("ai_post_theme") or "").strip()
            _cb = str(chosen_theme["settings"].get("ai_post_conditions") or "").strip()
            if ai_post_engine.extract_theme_candidates(_tb):
                box_theme_src = _tb
            elif ai_post_engine.extract_theme_candidates(_cb):
                box_theme_src = _cb
            if box_theme_src:
                selected_box_theme, box_idx, box_total, nxt_box_theme = ai_post_engine.get_next_ai_theme_from_box(
                    box_theme_src,
                    state_key=theme_state_key,
                    app_dir=get_app_dir(),
                    advance=False,
                    excluded_themes=excluded_test_themes,
                )
                if not selected_box_theme and excluded_test_themes:
                    logger.warning(f"🗄️ [{acc['handle']}] 全テーマがスキップDBに登録済みのため実行対象がありません。")
                    return
                cur_sum = ai_post_engine.format_theme_item_summary(selected_box_theme)
                nxt_sum = ai_post_engine.format_theme_item_summary(nxt_box_theme)
                nxt_idx = (box_idx % box_total) + 1
                cur_slot = ai_post_engine.get_theme_slot_label(box_theme_src, box_idx - 1)
                nxt_slot = ai_post_engine.get_theme_slot_label(box_theme_src, nxt_idx - 1)
                cur_slot_s = f" {cur_slot}" if cur_slot else ""
                nxt_slot_s = f" {nxt_slot}" if nxt_slot else ""
                logger.info(f"🎯 [{acc['handle']}] シート「{chosen_theme['sheet_name']}」 今のテーマ -> [{box_idx}/{box_total}{cur_slot_s}] {cur_sum}")
                logger.info(f"⏭️ [{acc['handle']}] シート「{chosen_theme['sheet_name']}」 次のテーマ -> [{nxt_idx}/{box_total}{nxt_slot_s}] {nxt_sum}")
        if not selected_box_theme:
            _log_current_and_next_theme(acc["handle"], chosen_theme["sheet_name"], chosen_theme, chosen_tweet)

        selected_hashtag = ""
        hashtag_state_key = f"{acc['clean_id']}::{chosen_theme['sheet_name']}"
        if chosen_theme.get("is_ai"):
            if not HAS_AI_ENGINE:
                logger.error("❌ ai_post_engine.py が見つからないためAIテスト投稿できません。")
                return
            raw_hashtags = chosen_theme["settings"].get("ai_hashtags", "")
            if raw_hashtags:
                selected_hashtag, tag_idx, tag_total, nxt_tag = ai_post_engine.get_next_ai_hashtag(
                    raw_hashtags,
                    state_key=hashtag_state_key,
                    app_dir=get_app_dir(),
                    advance=False,
                )
                if selected_hashtag:
                    logger.info(
                        f"🏷️ [{acc['handle']} / {chosen_theme['sheet_name']}] 今回のハッシュタグ -> {selected_hashtag} "
                        f"({tag_idx}/{tag_total}件目 / 次回: {nxt_tag})"
                    )
            prompt_src = replace_dynamic_tags(expand_spintax(chosen_tweet["raw_text"]))
            try:
                generated_txt, used_eng = ai_post_engine.generate_ai_post(
                    prompt_instruction=prompt_src,
                    ai_settings=chosen_theme["settings"],
                    account_name=acc.get("name") or acc["handle"],
                    clean_id=acc["clean_id"],
                    app_dir=get_app_dir(),
                    logger=logger,
                    selected_hashtag=selected_hashtag,
                    sheet_name=chosen_theme["sheet_name"],
                    selected_theme_item=selected_box_theme or None,
                )
            except Exception as ai_test_err:
                logger.warning(f"⏭️ AIテスト生成スキップ/失敗: {ai_test_err}")
                db_enabled = str(chosen_theme["settings"].get("ai_skip_db_enabled", "0")).strip().lower() not in ("0", "off", "false", "無効", "no")
                if db_enabled:
                    ai_post_engine.save_ai_skip_db_entry(
                        clean_id=acc["clean_id"],
                        reason=getattr(ai_test_err, "reason", "generation_failed"),
                        engine=getattr(ai_test_err, "engine", ""),
                        sheet_name=chosen_theme["sheet_name"],
                        theme_label=selected_box_theme or str(chosen_tweet.get("raw_text") or "")[:60],
                        matched_ng_words=getattr(ai_test_err, "matched_ng_words", None),
                        output_preview=getattr(ai_test_err, "output_preview", ""),
                        detail=str(ai_test_err),
                        app_dir=get_app_dir(),
                    )
                    if selected_box_theme and box_theme_src and HAS_AI_ENGINE:
                        ai_post_engine.advance_ai_theme_from_box(
                            box_theme_src,
                            state_key=theme_state_key,
                            app_dir=get_app_dir(),
                            excluded_themes=excluded_test_themes,
                        )
                return
            if is_stop_requested():
                logger.info("🛑 停止指示によりテスト投稿を中断しました。")
                return
            target_text = replace_dynamic_tags(generated_txt)
            if not target_text.strip() or ai_post_engine.is_ai_refusal_response(target_text):
                logger.error(f"🚫 AI生成が拒否またはスキップされたためテスト投稿を中止しました: {target_text[:60]}")
                return
            if ai_post_engine.is_search_or_loading_output(target_text):
                logger.error(f"⏳ AIがWeb検索・生成中の状態のためXへのテスト投稿を中止しました: {target_text[:60]}")
                return
            if selected_hashtag:
                target_text = ai_post_engine.apply_hashtag_to_post(target_text, selected_hashtag)
            ng_check_on_t = str(chosen_theme["settings"].get("ai_ng_check_enabled", "1")).strip().lower() not in ("0", "off", "false", "無効", "no")
            ng_spec_t = str(chosen_theme["settings"].get("ai_ng_words") or "").strip() if ng_check_on_t else ""
            if ng_spec_t:
                matched_ngs_t = ai_post_engine.find_ng_words_in_text(target_text, ng_spec_t)
                if matched_ngs_t:
                    logger.error(f"🚫 NG語句検出 ({', '.join(matched_ngs_t)}) のためテスト投稿をスキップしました: {target_text[:60]}")
                    return
            logger.info(f"✨ AIテスト生成 ({used_eng}): {target_text[:45]}...")
        else:
            target_text = replace_dynamic_tags(expand_spintax(chosen_tweet["raw_text"]))
        target_img = resolve_image_path(chosen_tweet["raw_img"], handle=acc["handle"])
        session_dir = resolve_session_dir(acc["handle"])

        logger.info(f"🧪 テスト対象: テーマ「{chosen_theme['sheet_name']}」行{chosen_tweet.get('row') or '-'} / {target_text[:40]}...")
        acc_rt_test, _ = load_account_runtime_settings(excel_path)
        show_browser_test = bool(acc_rt_test.get("show_browser", 1))
        stealth_env_test = bool(acc_rt_test.get("stealth_env", 1))
        concurrent_guard_test = bool(acc_rt_test.get("concurrent_guard", 1))
        startup_warmup_test = bool(acc_rt_test.get("startup_warmup", 1))
        idle_warmup_test = bool(acc_rt_test.get("idle_warmup", 1))

        guard_ok_t, guard_path_t, guard_msg_t = _acquire_account_concurrency_guard(
            session_dir, acc["clean_id"], enabled=concurrent_guard_test
        )
        if not guard_ok_t:
            logger.warning(f"🛡️ [{acc['handle']}] 同時稼働ガード発動: {guard_msg_t}")
            return

        set_active_bot_profile(acc["clean_id"])
        with sync_playwright() as p:
            context, page = None, None
            test_meta: dict = {}
            try:
                context = launch_browser_safely(
                    p,
                    session_dir,
                    show_browser=show_browser_test,
                    stealth_env=stealth_env_test,
                )
                page = context.pages[0] if len(context.pages) > 0 else context.new_page()
                apply_media_blocking(page)
                if acc.get("auth_token"):
                    context.add_cookies([{"name": "auth_token", "value": acc["auth_token"], "domain": ".x.com", "path": "/"}])

                perform_startup_warmup(page, acc["clean_id"], session_dir, enabled=startup_warmup_test)

                res = post_tweet_with_smart_retry(page, target_text, target_img, account_name=acc["clean_id"], out_meta=test_meta)
                if res == "success":
                    if target_img:
                        record_image_usage(target_img, acc["handle"])
                    if chosen_theme.get("is_ai"):
                        update_excel_status(
                            excel_path, chosen_theme["sheet_name"],
                            chosen_tweet.get("row"), chosen_tweet["status_col"], chosen_tweet["date_col"],
                            "有効"
                        )
                        if selected_hashtag and HAS_AI_ENGINE:
                            ai_post_engine.advance_ai_hashtag(
                                chosen_theme["settings"].get("ai_hashtags", ""),
                                state_key=hashtag_state_key,
                                app_dir=get_app_dir(),
                            )
                        if selected_box_theme and box_theme_src and HAS_AI_ENGINE:
                            ai_post_engine.advance_ai_theme_from_box(
                                box_theme_src,
                                state_key=theme_state_key,
                                app_dir=get_app_dir(),
                                excluded_themes=excluded_test_themes,
                            )
                    else:
                        update_excel_status(
                            excel_path, chosen_theme["sheet_name"],
                            chosen_tweet["row"], chosen_tweet["status_col"], chosen_tweet["date_col"],
                            "posted"
                        )
                    if HAS_PORTABILITY:
                        try:
                            account_portability.save_portable_session_from_context(
                                context, page, session_dir,
                                check_suspension_fn=check_suspension_or_lock,
                                logger=logger,
                            )
                        except Exception as ps_err:
                            logger.warning(f"⚠️ [ポータブルセッション保存警告] {ps_err}")

                    should_del_t, del_delay_t, del_max_cnt_t = resolve_post_delete_rule(
                        excel_path,
                        is_ai=bool(chosen_theme.get("is_ai")),
                        row_delete_time=chosen_tweet.get("delete_time", ""),
                    )
                    if should_del_t:
                        del_entry_t = enqueue_auto_delete(
                            clean_id=acc["clean_id"],
                            handle=acc["handle"],
                            post_url=test_meta.get("post_url", ""),
                            post_text=test_meta.get("posted_text", target_text),
                            kind="ai" if chosen_theme.get("is_ai") else "fixed",
                            delay_sec=del_delay_t,
                            max_count=del_max_cnt_t,
                            tweet_id=test_meta.get("tweet_id", ""),
                        )
                        logger.info(f"🗑️ [{acc['handle']}] テスト投稿の自動削除を予約 ({del_delay_t}秒後)")
                        if del_delay_t <= 20:
                            if not perform_idle_warmup_wait(page, del_delay_t, enabled=idle_warmup_test, handle=acc["handle"]):
                                ok_dt, msg_dt = delete_x_post_with_wait(page, del_entry_t, acc["handle"], acc["clean_id"])
                                if ok_dt:
                                    _mark_auto_delete_entry(del_entry_t["id"], "deleted")
                                else:
                                    logger.warning(f"⏳ テスト投稿の即時自動削除は再試行キューへ残します: {msg_dt}")
                    logger.info("✅ 1件テスト投稿が完了しました！")
                elif res == "aborted":
                    logger.info("🛑 テスト投稿を中断しました。")
                elif res.startswith("suspended:"):
                    susp_reason = res.replace("suspended:", "")
                    logger.critical(f"🚨 凍結・ロック検知: {susp_reason}")
                    blacklist_and_remove_account(acc["handle"], reason=susp_reason)
                else:
                    logger.warning(f"⚠️ テスト結果: {res}")
            finally:
                if context:
                    try:
                        context.close()
                    except Exception:
                        pass
                _release_account_concurrency_guard(guard_path_t)
                set_active_bot_profile(None)
    finally:
        switch_account_log(None)
        for fp in (pid_path, stop_flag_path, get_active_profile_file()):
            try:
                if os.path.exists(fp):
                    os.remove(fp)
            except Exception:
                pass


def run_session_check():
    """全プロファイルの X ログイン状態を軽量ヘッドレスチェックし session_status.json へ保存"""
    logger.info("==================================================")
    logger.info("🔍 全プロファイル X ログイン状態一括チェック開始")
    logger.info("==================================================")

    sessions_root = os.path.join(get_app_dir(), "browser_sessions")
    os.makedirs(sessions_root, exist_ok=True)
    accounts = load_accounts(include_paused=True)

    targets = []
    seen = set()
    for a in accounts:
        cid = a["clean_id"]
        if cid not in seen:
            seen.add(cid)
            targets.append((cid, a.get("auth_token", "")))
    for entry in sorted(os.listdir(sessions_root)):
        if entry == "_AI_DEDICATED_WINDOW":
            continue
        full = os.path.join(sessions_root, entry)
        if os.path.isdir(full):
            cid = entry.lstrip("_").lower()
            if cid not in seen:
                seen.add(cid)
                targets.append((cid, ""))

    results = {}
    status_path = os.path.join(get_app_dir(), "session_status.json")
    if os.path.exists(status_path):
        try:
            with open(status_path, "r", encoding="utf-8") as f:
                results = json.load(f)
        except Exception:
            results = {}

    fix_playwright_windows_driver()
    with sync_playwright() as p:
        for cid, tok in targets:
            if is_stop_requested():
                break
            sdir = resolve_session_dir(cid)
            status_label = "不明"
            detail = ""
            context = None
            try:
                if HAS_PORTABILITY:
                    try:
                        account_portability.prepare_profile_before_launch(sdir, logger=logger)
                    except Exception as reb_pre_err:
                        logger.warning(f"⚠️ [{cid}] ポータブル移行準備エラー: {reb_pre_err}")
                _cleanup_stale_session_locks(sdir, force_kill=False)
                kwargs = {
                    "user_data_dir": sdir,
                    "headless": True,
                    "viewport": {"width": 1280, "height": 800},
                    "args": ["--disable-blink-features=AutomationControlled"],
                }
                try:
                    context = p.chromium.launch_persistent_context(**kwargs, channel="chrome")
                except Exception:
                    context = p.chromium.launch_persistent_context(**kwargs)

                if HAS_PORTABILITY:
                    try:
                        account_portability.complete_profile_rebind_if_needed(context, sdir, logger=logger)
                    except Exception as reb_err:
                        logger.warning(f"⚠️ [{cid}] DPAPI再バインド警告: {reb_err}")

                page = context.pages[0] if len(context.pages) > 0 else context.new_page()
                apply_media_blocking(page)
                if tok:
                    context.add_cookies([{"name": "auth_token", "value": tok, "domain": ".x.com", "path": "/"}])

                page.goto("https://x.com/home", wait_until="domcontentloaded", timeout=25000)
                time.sleep(2.5)
                cur_url = (page.url or "").lower()
                susp = check_suspension_or_lock(page)
                if susp:
                    status_label = "凍結/制限"
                    detail = susp
                elif "login" in cur_url or "flow/login" in cur_url:
                    status_label = "要ログイン"
                    detail = "ログイン画面へリダイレクト"
                else:
                    status_label = "ログイン済み"
                    detail = "OK"
                    if HAS_PORTABILITY:
                        try:
                            account_portability.save_portable_session_from_context(
                                context, page, sdir,
                                check_suspension_fn=check_suspension_or_lock,
                                logger=logger,
                            )
                        except Exception as ps_err:
                            logger.warning(f"⚠️ [{cid}] ポータブルセッション保存警告: {ps_err}")
            except Exception as ce:
                err_s = str(ce)
                if "in use" in err_s.lower() or "lock" in err_s.lower() or "singleton" in err_s.lower():
                    status_label = "使用中(ロック)"
                else:
                    status_label = "確認エラー"
                detail = err_s[:80]
            finally:
                if context:
                    try:
                        context.close()
                    except Exception:
                        pass

            checked_at = datetime.now().strftime("%Y/%m/%d %H:%M:%S")
            results[cid] = {"status": status_label, "detail": detail, "checked_at": checked_at}
            logger.info(f"🔎 [{cid}] -> {status_label} ({detail})")

    try:
        with open(status_path, "w", encoding="utf-8") as f:
            json.dump(results, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    logger.info("✅ 全プロファイルチェック完了！")


def _update_single_session_status(clean_id: str, status_label: str, detail: str):
    status_path = os.path.join(get_app_dir(), "session_status.json")
    results = {}
    if os.path.exists(status_path):
        try:
            with open(status_path, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                results = loaded
        except Exception:
            results = {}
    results[clean_id.lstrip("_").lower()] = {
        "status": status_label,
        "detail": detail,
        "checked_at": datetime.now().strftime("%Y/%m/%d %H:%M:%S"),
    }
    try:
        with open(status_path, "w", encoding="utf-8") as f:
            json.dump(results, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def run_profile_rebind(target_profile: str):
    """手動Chrome起動前などに portable_session.json を現環境のDPAPI Chrome DBへ事前再バインドする"""
    if not HAS_PORTABILITY:
        logger.warning("⚠️ account_portability.py が見つかりません。")
        return
    clean_id = sanitize_filename_part(target_profile)
    sdir = resolve_session_dir(clean_id)
    need, reason = account_portability.should_rebind_profile(sdir)
    if not need:
        return

    logger.info(f"🔄 [{clean_id}] 再バインド開始 ({reason})")
    fix_playwright_windows_driver()
    account_portability.prepare_profile_before_launch(sdir, logger=logger)
    _cleanup_stale_session_locks(sdir, force_kill=False)

    with sync_playwright() as p:
        context = None
        try:
            kwargs = {
                "user_data_dir": sdir,
                "headless": True,
                "viewport": {"width": 1280, "height": 800},
                "args": ["--disable-blink-features=AutomationControlled"],
            }
            try:
                context = p.chromium.launch_persistent_context(**kwargs, channel="chrome")
            except Exception:
                context = p.chromium.launch_persistent_context(**kwargs)

            account_portability.complete_profile_rebind_if_needed(context, sdir, logger=logger)
            page = context.pages[0] if len(context.pages) > 0 else context.new_page()
            apply_media_blocking(page)
            try:
                page.goto("https://x.com/home", wait_until="domcontentloaded", timeout=20000)
                time.sleep(2.0)
                cur_url = (page.url or "").lower()
                susp = check_suspension_or_lock(page)
                if susp:
                    _update_single_session_status(clean_id, "凍結/制限", susp)
                elif "login" in cur_url or "flow/login" in cur_url:
                    _update_single_session_status(clean_id, "要ログイン", "再バインド後にログイン画面を確認")
                else:
                    _update_single_session_status(clean_id, "ログイン済み", "再バインド完了")
                    account_portability.save_portable_session_from_context(
                        context, page, sdir,
                        check_suspension_fn=check_suspension_or_lock,
                        logger=logger,
                    )
            except Exception as nav_e:
                logger.warning(f"⚠️ [{clean_id}] 再バインド後の確認遷移エラー: {nav_e}")
        finally:
            if context:
                try:
                    context.close()
                except Exception:
                    pass


def run_profile_session_capture(target_profile: str):
    """手動Chrome終了後などに portable_session.json を安全ガード付きで更新保存する"""
    if not HAS_PORTABILITY:
        logger.warning("⚠️ account_portability.py が見つかりません。")
        return
    clean_id = sanitize_filename_part(target_profile)
    sdir = resolve_session_dir(clean_id)
    if not os.path.isdir(sdir):
        return

    logger.info(f"💾 [{clean_id}] ポータブルセッションを確認・保存中...")
    fix_playwright_windows_driver()
    account_portability.prepare_profile_before_launch(sdir, logger=logger)
    _cleanup_stale_session_locks(sdir, force_kill=False)

    with sync_playwright() as p:
        context = None
        try:
            kwargs = {
                "user_data_dir": sdir,
                "headless": True,
                "viewport": {"width": 1280, "height": 800},
                "args": ["--disable-blink-features=AutomationControlled"],
            }
            try:
                context = p.chromium.launch_persistent_context(**kwargs, channel="chrome")
            except Exception:
                context = p.chromium.launch_persistent_context(**kwargs)

            account_portability.complete_profile_rebind_if_needed(context, sdir, logger=logger)
            page = context.pages[0] if len(context.pages) > 0 else context.new_page()
            apply_media_blocking(page)
            page.goto("https://x.com/home", wait_until="domcontentloaded", timeout=25000)
            time.sleep(2.5)

            cur_url = (page.url or "").lower()
            susp = check_suspension_or_lock(page)
            if susp:
                _update_single_session_status(clean_id, "凍結/制限", susp)
                logger.info(f"🛡️ [{clean_id}] 凍結/制限状態のため portable_session.json の上書きを保護しました。")
            elif "login" in cur_url or "flow/login" in cur_url:
                _update_single_session_status(clean_id, "要ログイン", "未ログイン")
                logger.info(f"🛡️ [{clean_id}] 未ログイン状態のため portable_session.json の上書きを保護しました。")
            else:
                ok, msg = account_portability.save_portable_session_from_context(
                    context, page, sdir,
                    check_suspension_fn=check_suspension_or_lock,
                    logger=logger,
                )
                if ok:
                    _update_single_session_status(clean_id, "ログイン済み", "OK")
                else:
                    _update_single_session_status(clean_id, "要確認", msg)
        except Exception as ce:
            logger.warning(f"⚠️ [{clean_id}] セッション保存確認エラー: {ce}")
        finally:
            if context:
                try:
                    context.close()
                except Exception:
                    pass


def main():
    import argparse
    parser = argparse.ArgumentParser(description="X Browser Auto Tweet Bot")
    parser.add_argument("--test-account", type=str, default="", help="指定アカウントのみ1件テスト投稿")
    parser.add_argument("--test-theme", type=str, default="", help="テスト投稿時の対象テーマシート名")
    parser.add_argument("--check-sessions", action="store_true", help="全プロファイルのログイン状態をチェック")
    parser.add_argument("--rebind-profile", type=str, default="", help="指定プロファイルのDPAPI移行再バインドを実行")
    parser.add_argument("--save-session", type=str, default="", help="指定プロファイルのポータブルセッションを保存")
    args, _unknown = parser.parse_known_args()

    is_utility_cmd = bool(args.check_sessions or args.test_account or args.rebind_profile or args.save_session)
    try:
        if args.check_sessions:
            run_session_check()
        elif args.rebind_profile:
            run_profile_rebind(args.rebind_profile)
        elif args.save_session:
            run_profile_session_capture(args.save_session)
        elif args.test_account:
            run_single_test(args.test_account, args.test_theme)
        else:
            safe_run()
    except Exception as e:
        logger.critical(f"重大なエラーが発生しました: {e}")
        logger.critical(traceback.format_exc())
        if not is_utility_cmd:
            print("\n" + "=" * 60)
            print("エラーが発生したため停止しました。")
            print("キーを押すと画面を閉じます...")
            print("=" * 60)
            input()
    finally:
        close_account_log()


if __name__ == "__main__":
    main()
