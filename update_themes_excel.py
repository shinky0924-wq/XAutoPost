#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excelファイル テーマ別レイアウト移行＆見やすいカラーリング＋削除耐性書式設定ツール
--------------------------------------------------------------------
1. 不要になった「日常ツイート」「設定」シートを削除（旧「設定」の値はテーマ設定へ自動引き継ぎ）
2. 各テーマシートを以下の統一フォーマットへ整理・アップグレード:
   [1行目] 実行時間 | 曜日 | ポスト間隔 | 投稿モード | 有効/無効 | メモ
   [2行目] 0:00-0:00 | 毎日 | 120~360分 | 1: ランダム | 有効 | 投稿モード: 0=上から順 ...
   [3行目] （区切り空行）
   [4行目] No | ツイート文章 | 投稿時間 | 画像パス | ステータス | 投稿日時
   [5行目〜200行目] 投稿データ＆事前書式設定済みテンプレート行
3. セル値をDeleteキー等で削除・上書きしても罫線や背景色・ステータス色が消えないよう、
   200行目まで事前書式設定＋Excel条件付き書式（Conditional Formatting）を付与します。
"""

import os
import re
import glob
import unicodedata
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation


SETTINGS_HEADERS = ["実行時間", "曜日", "ポスト間隔", "投稿モード", "有効/無効", "メモ"]
DEFAULT_MEMO = (
    "投稿モード: 0=上から順 / 1=ランダム (数字だけでもOK) ｜ "
    "下のシートを追加・複製するとテーマ別に管理できます"
)
TWEET_HEADERS = ["No", "ツイート文章", "投稿時間", "画像パス", "ステータス", "投稿日時", "削除時間"]

AUTO_DELETE_SHEET_NAME = "自動削除設定"
ACCOUNT_SETTINGS_SHEET_NAME = "アカウント設定"
AI_NG_WORDS_SHEET_NAME = "AI出力NG語句"
LEGACY_IGNORED_SHEETS = {
    "設定",
    "日常ツイート",
    AUTO_DELETE_SHEET_NAME,
    ACCOUNT_SETTINGS_SHEET_NAME,
    AI_NG_WORDS_SHEET_NAME,
}

AUTO_DELETE_HEADERS = [
    "自動削除アクション",
    "対象説明",
    "自動削除(1=ON/0=OFF)",
    "削除までの最小時間",
    "削除までの最大時間",
    "1回の最大削除件数(0=全件)",
    "時間単位(分/秒/時間)",
]

DEFAULT_AUTO_DELETE_ROWS = [
    {
        "kind": "fixed",
        "action": "固定ポスト自動削除",
        "description": "固定ポスト（基本・各テーマシート）投稿後の自動削除（※各行「削除時間」空欄時に適用）",
        "enabled": 0,
        "min_time": 30,
        "max_time": 60,
        "max_count": 0,
        "unit": "分",
    },
    {
        "kind": "ai",
        "action": "AIポスト自動削除",
        "description": "AIポスト投稿後の自動削除（1=ONでAI生成投稿を自動削除）",
        "enabled": 1,
        "min_time": 1,
        "max_time": 10,
        "max_count": 0,
        "unit": "秒",
    },
]

DEFAULT_ACCOUNT_SETTINGS = {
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

DETECTION_COUNTERMEASURE_DEFS = [
    (
        "show_browser",
        "画面表示(1=ON/0=OFF)",
        "ブラウザ画面を表示して操作する設定です。1=ON: 通常のChrome画面を表示（人間らしい操作に見え、Bot検知・再ログイン要求対策に推奨） / 0=OFF: 画面を出さず裏で動作（軽量ですが検知リスクが上がります）",
    ),
    (
        "concurrent_guard",
        "同時稼働ガード(1=ON/0=OFF)",
        "同じアカウントの二重起動・他PCとの同時稼働を防ぐ機能です。1=ON: 同一PCでの重複起動や共有フォルダ経由の別PC同時ログインを自動ブロックし、強制ログアウトやロックを防止 / 0=OFF: 競合チェックを行わず起動",
    ),
    (
        "stealth_env",
        "ステルス・環境整合(1=ON/0=OFF)",
        "X側の自動化検知・環境不一致ログアウトを防ぐ保護機能です。1=ON: タイムゾーンを日本(Asia/Tokyo)に固定し、WebDriver痕跡隠し・WebRTCのIP漏れ防止・アカウントごとの自然な画面サイズ維持を実施 / 0=OFF: 標準ブラウザのまま動作",
    ),
    (
        "startup_warmup",
        "起動時ウォームアップ(1=ON/0=OFF)",
        "アプリ（ブラウザ）起動・アカウント切替直後にホームタイムラインを人間のように閲覧・スクロールする慣らし運転機能です（通常約5〜8秒 / 別PC移行ZIP直後は約10〜15秒）。1=ON: 起動直後に自動でタイムライン閲覧し、いきなりDM/リプを連発することによる検知・再ログイン要求を防止（推奨） / 0=OFF: 起動時の閲覧をスキップ",
    ),
    (
        "idle_warmup",
        "待機中ウォームアップ(1=ON/0=OFF)",
        "ターゲット間のランダム待機中（8秒以上の待機時）にホームタイムラインを自然に閲覧・スクロールする慣らし運転機能です。1=ON: 待機時間を増やさず本来の待機枠の中でタイムラインを閲覧し、人間らしい操作リズムを維持（推奨） / 0=OFF: 待機中は画面を動かさず待機のみ実施",
    ),
]

AI_SKIP_SETTING_DEFS = [
    (
        "ai_same_retry_enabled",
        "生成不可時・同一AI再試行(1=ON/0=OFF)",
        "onoff",
        "AIが生成拒否・空欄・エラーを返した際、スキップする前に同じAIへ再送信するか設定します。1=ON: 下の「同一AI再試行回数」まで再試行して不可ならスキップ（推奨） / 0=OFF: 再試行せず1回で即スキップ",
    ),
    (
        "ai_same_retry_count",
        "同一AI再試行回数(回)",
        "int",
        "上の「同一AI再試行」が1=ONの時、同じAIへ最大何回まで文章を投げて生成できなければスキップするか指定します（初期値: 3回 / 3回連続で生成不可の場合のみスキップ）",
    ),
    (
        "ai_skip_wait_min",
        "スキップ時待機時間最小(分)",
        "float",
        "ターゲットをスキップした後に次のターゲットへ進むまでの最短待機時間（分単位）です。0=待機なしで即次へ（例: 1〜3分なら「1」を入力 / 小数0.5分=30秒も指定可）",
    ),
    (
        "ai_skip_wait_max",
        "スキップ時待機時間最大(分)",
        "float",
        "ターゲットをスキップした後に次のターゲットへ進むまでの最長待機時間（分単位）です。最小〜最大の間でランダム待機します（最小・最大とも0なら待機なしで即次へ）",
    ),
    (
        "ai_skip_db_enabled",
        "スキップ時DB登録(1=ON/0=OFF)",
        "onoff",
        "ターゲットをスキップした際、重複防止DBへ履歴登録するか指定します。0=OFF: DB登録しない（初期値:次回以降も対象として再試行可） / 1=ON: スキップ対象もDB登録して以後の巡回から除外",
    ),
    (
        "ai_ng_check_enabled",
        "AI出力NG語句チェック(1=ON/0=OFF)",
        "onoff",
        "AIが生成した文章に「AI出力NG語句」シートで有効(1=ON)になっている語句が含まれていた場合、送信せずスキップします（同一AI再試行ON時は指定回数再試行後にスキップ）。",
    ),
]

AI_NG_WORDS_HEADERS = [
    "NG語句（AI出力に含まれたらスキップ）",
    "有効(1=ON/0=OFF)",
    "メモ・備考",
]

DEFAULT_AI_NG_WORDS_ROWS = [
    {"word": "この投稿者に向けて", "enabled": 1, "memo": "AI作成拒否の定型前置き"},
    {"word": "作成することはできません", "enabled": 1, "memo": "AI作成拒否文"},
    {"word": "できかねます", "enabled": 1, "memo": "AI拒否表現"},
    {"word": "成人確認を徹底し", "enabled": 1, "memo": "AI倫理ガイドライン定型文"},
    {"word": "法令順守について事実だけを明示", "enabled": 1, "memo": "AI倫理ガイドライン定型文"},
    {"word": "お答えできません", "enabled": 1, "memo": "AIリクエスト拒否"},
    {"word": "控えさせていただきます", "enabled": 1, "memo": "AI作成拒否表現"},
    {"word": "ポリシーに反する", "enabled": 1, "memo": "AIポリシー違反警告"},
    {"word": "ガイドラインに違反", "enabled": 1, "memo": "AIガイドライン警告"},
    {"word": "I cannot create", "enabled": 1, "memo": "英語AI作成拒否"},
    {"word": "I'm sorry, but", "enabled": 1, "memo": "英語AI拒否前置き"},
]

AI_BASIC_HEADERS = ["実行時間", "曜日", "ポスト間隔", "投稿モード", "有効/無効", "メモ"]
AI_ENGINE_HEADERS = [
    "AIエンジン",
    "AIモデル名(空欄=既定モデル自動)",
    "AIフォールバック候補(空欄=自動切替/off=切替なし)",
    "AI専用ウィンドウ連携(1=ON/0=OFF)",
    "AI APIキー / 接続URL",
    "ハッシュタグ(半角#出力 / ,複数時は順番)",
]
AI_SKIP_CONTROL_HEADERS = [
    "同一AIリトライ(1=ON/0=OFF)",
    "NG語句(,・改行区切り / 出力時スキップ)",
    "同一AIリトライ回数",
    "スキップ時待機時間(〇分～〇分)",
    "スキップ時DB登録(1=ON/0=OFF)",
    "拒否/NG時動作ルール",
]
DEFAULT_AI_SKIP_WAIT_RANGE = "0~0分"
DEFAULT_AI_RETRY_COUNT = 3
DEFAULT_AI_SKIP_RULE_MEMO = "ポリシー拒否・NG語句時は同一AI再試行後にスキップ"
AI_PROMPT_HEADERS = ["No", "AIプロンプト / 個別テーマ指示（空欄時は上の作成手順を使用）", "投稿時間", "画像パス", "有効/無効", "最終生成日時"]
DEFAULT_AI_MEMO = "例: フレンドリーで共感されやすい口調・絵文字1〜2個・ハッシュタグは1個まで（カンマ区切りでエンジン・モデル・API複数指定＆失敗時自動切替に対応）"
AI_ENGINE_LIST_GUIDE = (
    "【①ログイン・API不要(7種): duckai ➔ gemini ➔ venice ➔ plai ➔ deepai ➔ copilot ➔ pollinations】\n"
    "【②その他(API設定済・ローカル起動中・開いているタブのみ/13種): groq ➔ gemini ➔ chatgpt ➔ grok ➔ claude ➔ perplexity ➔ deepseek ➔ qwen ➔ mistral ➔ openrouter ➔ ollama ➔ lmstudio ➔ chrome_builtin】\n"
    "※①の後に②へ移行 / geminiにAPIキー設定時はAPI実行しAPIエラー時はAI専用窓のWeb版へ自動フォールバック（リトライ・スキップ・NG語句は「アカウント設定」「AI出力NG語句」シートで設定）"
)

LEGACY_DEFAULT_EXAMPLES = (
    "例1: 朝のたった5分で今日やることを3つだけ書き出すようにしたら、1日の焦りが驚くほど減りました。全部完璧にやろうとしない方が案外うまくいきますよね✨\n"
    "例2: 「あとでやろう」はだいたい忘れるので、2分で終わることはその場で片付けるようにしています。小さなストレスが溜まらなくておすすめです。"
)
LEGACY_DEFAULT_OUTPUT_RULES = (
    "※出力は投稿するメッセージ本文のみ（140文字以内）で返してください。挨拶や前置き（例：「了解しました」「投稿案:」）や引用符などの余計な注釈は一切含めないでください。",
    "※出力は投稿するメッセージ本文のみ（140文字以内・URLや出典リンクは含めない）で返してください。挨拶や前置き（例：「了解しました」「投稿案:」）や引用符などの余計な注釈は一切含めないでください。",
)

AI_PROMPT_PROFILE_DEFS = [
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

TEMPLATE_MAX_ROW = 200


def _norm(val) -> str:
    if val is None:
        return ""
    return unicodedata.normalize("NFKC", str(val)).strip()


def _extract_legacy_settings(wb) -> dict:
    """旧「設定」シートがあれば値（実行時間・間隔・モード）を救出する"""
    res = {
        "time_range": "0:00-0:00",
        "weekdays": "毎日",
        "interval": "120~360分",
        "mode": "1: ランダム",
        "active": "有効",
    }
    if "設定" not in wb.sheetnames:
        return res

    ws = wb["設定"]
    try:
        c_min = ws.cell(3, 1).value
        c_max = None
        for col in range(2, ws.max_column + 1):
            if str(ws.cell(3, col).value or "").strip() in ("~", "〜", "～"):
                c_max = ws.cell(3, col + 1).value
                break
        if c_max is None:
            c_max = ws.cell(3, 4).value

        if c_min is not None:
            try:
                v_min = max(1, int(float(_norm(c_min))))
                v_max = max(v_min, int(float(_norm(c_max)))) if c_max is not None else v_min
                res["interval"] = f"{v_min}~{v_max}分"
            except Exception:
                pass

        for r in range(1, ws.max_row + 1):
            val = _norm(ws.cell(r, 1).value)
            if "時:分" in val or "ツイート実行時間" in val:
                target_r = r + 1 if "時:分" in val else r + 2
                s_val = _norm(ws.cell(target_r, 1).value)
                e_val = _norm(ws.cell(target_r, 3).value)
                if s_val and e_val:
                    res["time_range"] = f"{s_val}-{e_val}"
                break

        for r in range(4, ws.max_row + 1):
            val_text = _norm(ws.cell(r, 1).value)
            if "モード" in val_text and r + 2 <= ws.max_row:
                m_val = _norm(ws.cell(r + 2, 1).value)
                if m_val in ("0", "上から順"):
                    res["mode"] = "0: 上から順"
                elif m_val in ("1", "ランダム"):
                    res["mode"] = "1: ランダム"
                break
    except Exception:
        pass
    return res


def _parse_active_flag_str(raw_val, default: str = "有効") -> str:
    s = _norm(raw_val)
    if not s:
        return default
    low = s.lower()
    if low in ("無効", "停止", "off", "false", "0", "disable", "disabled", "no", "×", "✕"):
        return "無効"
    if low in ("有効", "on", "true", "1", "enable", "enabled", "yes", "○", "◯"):
        return "有効"
    return default


def _parse_banner_settings_dynamic(ws, settings: dict) -> bool:
    """Row 1 のヘッダー名を動的スキャンして Row 2 の設定値を読む（D/E列ズレ防止）"""
    if not _is_theme_settings_row(ws):
        return False

    max_c = min(max(ws.max_column, 6), 12)
    col_map: dict[str, int] = {}
    for c in range(1, max_c + 1):
        h = _norm(ws.cell(1, c).value).lower()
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

    t_range = _norm(ws.cell(2, col_map.get("time_range", 1)).value)
    wk = _norm(ws.cell(2, col_map.get("weekdays", 2)).value)
    iv = _norm(ws.cell(2, col_map.get("interval", 3)).value)
    if t_range:
        settings["time_range"] = t_range
    if wk:
        settings["weekdays"] = wk
    if iv:
        settings["interval"] = iv

    act_col = col_map.get("active")
    mode_col = col_map.get("mode")
    memo_col = col_map.get("memo")

    # 古い5列シート（D1=有効/無効, E1=メモ）またはヘッダー一部欠損対策
    if act_col is None:
        d2_val = _norm(ws.cell(2, 4).value)
        d2_low = d2_val.lower()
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
        md = _norm(ws.cell(2, mode_col).value)
        if md:
            if md.startswith("0") or ("上" in md and "ランダム" not in md):
                settings["mode"] = "0: 上から順"
            elif md.startswith("1") or "ランダム" in md:
                settings["mode"] = "1: ランダム"
            else:
                settings["mode"] = md

    raw_act = _norm(ws.cell(2, act_col).value)
    if raw_act:
        settings["active"] = _parse_active_flag_str(raw_act, default=settings.get("active", "有効"))

    if memo_col is not None:
        memo_v = str(ws.cell(2, memo_col).value or "").strip()
        if memo_v:
            settings["memo"] = memo_v
    return True


def _is_ai_sheet(ws, sheet_name: str = "") -> bool:
    name = _norm(sheet_name or getattr(ws, "title", ""))
    name_low = name.lower()
    if name == AUTO_DELETE_SHEET_NAME:
        return False
    max_scan_r = min(max(ws.max_row, 1), 35)
    for r in range(1, min(max_scan_r, 12) + 1):
        a_val = _norm(ws.cell(r, 1).value)
        if "AIエンジン" in a_val or "プロンプト項目" in a_val:
            return True
    for r in range(1, max_scan_r + 1):
        for c in (1, 2):
            v = _norm(ws.cell(r, c).value).lower()
            if v.startswith("aiプロンプト"):
                return True
    if name_low in ("自動削除設定", "アカウント設定", "ai出力ng語句"):
        return False
    if name_low.startswith("aiポスト") or name_low == "ai" or ("ai" in name_low and "自動削除" not in name_low and "ng語句" not in name_low):
        return True
    return False


def _is_theme_settings_row(ws) -> bool:
    a1 = _norm(ws.cell(1, 1).value)
    b1 = _norm(ws.cell(1, 2).value)
    c1 = _norm(ws.cell(1, 3).value)
    return "実行時間" in a1 and ("曜日" in b1 or "間隔" in c1)


def _find_tweet_header_row(ws) -> int | None:
    max_scan = min(45, max(ws.max_row, 1))
    header_names = (
        "ツイート文章",
        "ポスト文章",
        "ツイート本文",
        "本文",
        "text",
        "AIプロンプト / テーマ指示文",
        "AIプロンプト / 個別テーマ指示(空欄時は上の【プロンプト】を使用)",
        "AIプロンプト / 個別テーマ指示（空欄時は上の【プロンプト】を使用）",
        "AIプロンプト",
        "プロンプト",
    )
    for r in range(1, max_scan + 1):
        max_c = min(ws.max_column, 12)
        start_c = 2 if max_c >= 2 else 1
        row_vals = [_norm(ws.cell(r, c).value) for c in range(start_c, max_c + 1)]
        for v in row_vals:
            if v in header_names or v.lower().startswith("aiプロンプト"):
                return r
    return None


def _find_ai_engine_row(ws) -> int | None:
    for r in range(1, min(ws.max_row, 12) + 1):
        if "AIエンジン" in _norm(ws.cell(r, 1).value):
            return r
    return None


def _has_ai_skip_control_row(ws) -> bool:
    for ctrl_r in range(3, min(10, ws.max_row + 1)):
        row_hdrs = [_norm(ws.cell(ctrl_r, c).value) for c in range(1, 7)]
        joined_hdr = " ".join(row_hdrs)
        if ("NG語句" in joined_hdr) or ("同一AIリトライ" in joined_hdr) or ("スキップ時待機時間" in joined_hdr) or ("スキップ時DB" in joined_hdr):
            return True
    return False


def _read_ai_sheet_data(ws, fallback_settings: dict | None = None) -> tuple[dict, list[dict]]:
    fb = fallback_settings or {}
    settings = {
        "time_range": fb.get("time_range", "0:00-0:00"),
        "weekdays": fb.get("weekdays", "毎日"),
        "interval": fb.get("interval", "120~360分"),
        "mode": fb.get("mode", "1: ランダム"),
        "active": fb.get("active", "有効"),
        "memo": DEFAULT_AI_MEMO,
        "ai_engine": "duckai",
        "ai_model": "",
        "ai_fallback": "",
        "ai_window_link": "1",
        "ai_api_or_url": "",
        "ai_hashtags": "",
        "ai_same_retry_enabled": "1",
        "ai_ng_words": "",
        "ai_same_retry_count": str(DEFAULT_AI_RETRY_COUNT),
        "ai_skip_wait_range": DEFAULT_AI_SKIP_WAIT_RANGE,
        "ai_skip_db_enabled": "1",
    }

    _parse_banner_settings_dynamic(ws, settings)

    eng_hdr_r = _find_ai_engine_row(ws)
    if eng_hdr_r is not None and eng_hdr_r + 1 <= ws.max_row:
        eng_val_r = eng_hdr_r + 1
        eng = _norm(ws.cell(eng_val_r, 1).value).lower()
        if eng:
            settings["ai_engine"] = eng
        settings["ai_model"] = str(ws.cell(eng_val_r, 2).value or "").strip()
        settings["ai_fallback"] = str(ws.cell(eng_val_r, 3).value or "").strip()
        raw_win = _norm(ws.cell(eng_val_r, 4).value).lower()
        if raw_win in ("0", "off", "false", "無効", "no"):
            settings["ai_window_link"] = "0"
        elif raw_win:
            settings["ai_window_link"] = "1"
        settings["ai_api_or_url"] = str(ws.cell(eng_val_r, 5).value or "").strip()
        settings["ai_hashtags"] = str(ws.cell(eng_val_r, 6).value or "").strip()

    # Rows 3..8: NG語句・同一AIリトライ・スキップ待機時間・スキップDB登録コントロール行を動的検出
    for ctrl_r in range(3, min(9, ws.max_row + 1)):
        row_hdrs = [_norm(ws.cell(ctrl_r, c).value) for c in range(1, 7)]
        joined_hdr = " ".join(row_hdrs)
        if ("NG語句" in joined_hdr) or ("同一AIリトライ" in joined_hdr) or ("スキップ時待機時間" in joined_hdr) or ("スキップ時DB" in joined_hdr):
            val_r = ctrl_r + 1
            if val_r <= ws.max_row:
                raw_re = _norm(ws.cell(val_r, 1).value).lower()
                if raw_re in ("0", "off", "false", "無効", "no"):
                    settings["ai_same_retry_enabled"] = "0"
                elif raw_re:
                    settings["ai_same_retry_enabled"] = "1"
                settings["ai_ng_words"] = str(ws.cell(val_r, 2).value or "").strip()
                raw_cnt = _norm(ws.cell(val_r, 3).value)
                if raw_cnt:
                    try:
                        settings["ai_same_retry_count"] = str(max(1, min(10, int(float(raw_cnt)))))
                    except Exception:
                        settings["ai_same_retry_count"] = str(DEFAULT_AI_RETRY_COUNT)
                raw_wait = str(ws.cell(val_r, 4).value or "").strip()
                if raw_wait:
                    settings["ai_skip_wait_range"] = raw_wait
                raw_db = _norm(ws.cell(val_r, 5).value).lower()
                if raw_db in ("0", "off", "false", "無効", "no"):
                    settings["ai_skip_db_enabled"] = "0"
                elif raw_db:
                    settings["ai_skip_db_enabled"] = "1"
            break

    # 14項目および旧14/15項目・初期シートからの互換マッピング（番号衝突なし）
    label_to_key: dict[str, str] = {}
    for num_idx, d in enumerate(AI_PROMPT_PROFILE_DEFS):
        norm_lbl = _norm(d["label"])
        num_s = f"{num_idx:02d}"
        label_to_key[norm_lbl] = d["key"]
        label_to_key[f"# {norm_lbl}"] = d["key"]
        label_to_key[f"{num_s}. {norm_lbl}"] = d["key"]
        label_to_key[f"{num_s} {norm_lbl}"] = d["key"]

    label_to_key.update({
        # 14項目の表記揺れ
        "導入文": "ai_intro",
        "固定プロンプト": "ai_intro",
        "00. 導入文": "ai_intro",
        "00 導入文": "ai_intro",
        "あなたの役割": "ai_role",
        "01. あなたの役割": "ai_role",
        "01 あなたの役割": "ai_role",
        "キャラ設定": "ai_persona",
        "02. キャラ設定": "ai_persona",
        "02 キャラ設定": "ai_persona",
        "ターゲット層": "ai_target_audience",
        "03. ターゲット層": "ai_target_audience",
        "03 ターゲット層": "ai_target_audience",
        "ポストの目的": "ai_post_purpose",
        "04. ポストの目的": "ai_post_purpose",
        "04 ポストの目的": "ai_post_purpose",
        "アカウント知識DB": "ai_knowledge",
        "アカウント知識db": "ai_knowledge",
        "05. アカウント知識DB": "ai_knowledge",
        "05 アカウント知識DB": "ai_knowledge",
        "投稿テーマ(切り口)": "ai_post_theme",
        "06. 投稿テーマ(切り口)": "ai_post_theme",
        "06 投稿テーマ(切り口)": "ai_post_theme",
        "具体的なCTA(行動喚起)": "ai_post_goal",
        "具体的なCTA": "ai_post_goal",
        "07. 具体的なCTA(行動喚起)": "ai_post_goal",
        "07 具体的なCTA(行動喚起)": "ai_post_goal",
        "口調・文体ルール": "ai_tone_rules",
        "08. 口調・文体ルール": "ai_tone_rules",
        "08 口調・文体ルール": "ai_tone_rules",
        "今回のポスト条件・依頼内容": "ai_post_conditions",
        "09. 今回のポスト条件・依頼内容": "ai_post_conditions",
        "09 今回のポスト条件・依頼内容": "ai_post_conditions",
        "ポスト作成指示": "ai_main_prompt",
        "10. ポスト作成指示": "ai_main_prompt",
        "10 ポスト作成指示": "ai_main_prompt",
        "作成方針(自動選定)": "ai_creation_policy",
        "11. 作成方針(自動選定)": "ai_creation_policy",
        "11 作成方針(自動選定)": "ai_creation_policy",
        "NGルール": "ai_ng_rules",
        "12. NGルール": "ai_ng_rules",
        "12 NGルール": "ai_ng_rules",
        # 旧14/15項目・初期シート互換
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
        "13. 出力ルール": "ai_output_rules",
        "13 出力ルール": "ai_output_rules",
        "15. 出力ルール": "ai_output_rules",
        "出力ルール": "ai_output_rules",
        "ハッシュタグ": "ai_hashtags",
        "固定ハッシュタグ": "ai_hashtags",
        "NG語句": "ai_ng_words",
        "ng語句": "ai_ng_words",
    })

    header_row = _find_tweet_header_row(ws) or (9 + len(AI_PROMPT_PROFILE_DEFS) + 1)
    profile_scan_start = 6
    for pr_hdr in range(4, min(header_row, 15)):
        if "プロンプト項目" in _norm(ws.cell(pr_hdr, 1).value):
            profile_scan_start = pr_hdr + 1
            break
    profile_scan_end = min(ws.max_row, max(header_row - 1, profile_scan_start), 45)

    captured_rows: list[dict] = []
    seen_profile_labels = False
    for r in range(profile_scan_start, profile_scan_end + 1):
        raw_col_a = str(ws.cell(r, 1).value or "").strip()
        raw_lbl = _norm(raw_col_a).lstrip("#").strip()
        if not raw_lbl:
            continue
        if ("プロンプト項目" in raw_lbl) or ("同一AIリトライ" in raw_lbl) or ("利用可能" in raw_lbl) or raw_lbl.startswith("【①") or raw_lbl.startswith("【ログイン"):
            continue
        lbl_sp = re.sub(r"\s+", " ", raw_lbl)
        target_key = label_to_key.get(raw_lbl) or label_to_key.get(lbl_sp)
        if not target_key:
            stripped = re.sub(r"^\d+[\.．\s]*", "", lbl_sp).strip()
            target_key = label_to_key.get(stripped)

        val = ws.cell(r, 2).value
        val_s = "" if val is None else str(val)
        desc_s = str(ws.cell(r, 4).value or "").strip()
        if target_key or (val_s and not raw_lbl.startswith("※")):
            seen_profile_labels = True
            captured_rows.append({"label": raw_col_a, "value": val_s, "desc": desc_s})

        if target_key and not target_key.startswith("_legacy_"):
            settings[target_key] = val_s

    # 既存シートで1つもプロンプト行が存在しない新規シートのみデフォルト値を補完し、
    # 既存シートの空欄セルやカスタム項目は絶対に上書き・変更しない
    std_labels = {_norm(d["label"]) for d in AI_PROMPT_PROFILE_DEFS}
    captured_norm_labels = [_norm(item["label"]).lstrip("#").strip() for item in captured_rows]
    if not seen_profile_labels:
        for d in AI_PROMPT_PROFILE_DEFS:
            settings.setdefault(d["key"], d["default"])
    else:
        for d in AI_PROMPT_PROFILE_DEFS:
            settings.setdefault(d["key"], "")
        if captured_norm_labels and (len(captured_rows) != len(AI_PROMPT_PROFILE_DEFS) or any(lbl not in std_labels for lbl in captured_norm_labels)):
            settings["_custom_profile_rows"] = captured_rows

    prompts: list[dict] = []
    for r in range(header_row + 1, ws.max_row + 1):
        txt = str(ws.cell(r, 2).value or "").strip()
        pt = str(ws.cell(r, 3).value or "").strip()
        img = str(ws.cell(r, 4).value or "").strip()
        st = _norm(ws.cell(r, 5).value)
        dt = str(ws.cell(r, 6).value or "").strip()
        if not txt and not img and not pt:
            continue
        prompts.append({
            "no": ws.cell(r, 1).value,
            "text": txt,
            "post_time": pt,
            "image": img,
            "status": "無効" if st in ("無効", "停止", "OFF", "off", "0", "false") else "有効",
            "posted_at": dt,
        })
    return settings, prompts


def _read_existing_sheet_data(ws, fallback_settings: dict) -> tuple[dict, list[dict]]:
    settings = dict(fallback_settings)
    _parse_banner_settings_dynamic(ws, settings)

    header_row = _find_tweet_header_row(ws)
    tweets: list[dict] = []

    if header_row is not None:
        col_map = {"no": None, "text": None, "post_time": None, "image": None, "status": None, "posted_at": None, "delete_time": None}
        for c in range(1, ws.max_column + 1):
            h = _norm(ws.cell(header_row, c).value).lower()
            if h in ("no", "no.", "id", "番号"):
                col_map["no"] = c
            elif h in ("ツイート文章", "ポスト文章", "ツイート本文", "ポスト本文", "本文", "text"):
                col_map["text"] = c
            elif h in ("投稿時間", "投稿時間帯", "時間指定", "post_time", "time"):
                col_map["post_time"] = c
            elif h in ("画像パス", "画像", "画像フォルダ", "image_path", "image"):
                col_map["image"] = c
            elif h in ("ステータス", "status"):
                col_map["status"] = c
            elif h in ("投稿日時", "posted_at"):
                col_map["posted_at"] = c
            elif "削除時間" in h or h in ("delete_time", "auto_delete"):
                col_map["delete_time"] = c

        if col_map["text"] is None:
            col_map["text"] = 2

        for r in range(header_row + 1, ws.max_row + 1):
            raw_text = ws.cell(r, col_map["text"]).value
            text_str = str(raw_text).strip() if raw_text is not None else ""
            raw_img = ws.cell(r, col_map["image"]).value if col_map["image"] else ""
            img_str = str(raw_img).strip() if raw_img is not None else ""
            raw_pt = ws.cell(r, col_map["post_time"]).value if col_map["post_time"] else ""
            pt_str = str(raw_pt).strip() if raw_pt is not None else ""
            raw_st = ws.cell(r, col_map["status"]).value if col_map["status"] else ""
            st_str = str(raw_st).strip() if raw_st is not None else ""
            raw_dt = ws.cell(r, col_map["posted_at"]).value if col_map["posted_at"] else ""
            dt_str = str(raw_dt).strip() if raw_dt is not None else ""
            raw_del = ws.cell(r, col_map["delete_time"]).value if col_map["delete_time"] else ""
            del_str = str(raw_del).strip() if raw_del is not None else ""
            raw_no = ws.cell(r, col_map["no"]).value if col_map["no"] else None

            if not text_str and not img_str and not pt_str:
                continue

            tweets.append({
                "no": raw_no,
                "text": text_str,
                "post_time": pt_str,
                "image": img_str,
                "status": st_str,
                "posted_at": dt_str,
                "delete_time": del_str,
            })

    return settings, tweets


def _apply_theme_sheet_design(ws, settings: dict, tweets: list[dict]):
    """テーマシートにカラーデザイン＆削除耐性書式（200行事前書式＋条件付き書式）を適用"""
    # 既存の条件付き書式と結合セルをリセットしてクリーン適用
    ws.conditional_formatting._cf_rules.clear()
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))

    # 全セルいったんクリア（既存最大行まで）
    clear_until = max(ws.max_row, TEMPLATE_MAX_ROW)
    for r in range(1, clear_until + 1):
        for c in range(1, 9):
            cell = ws.cell(r, c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()

    # ===== スタイル定義 =====
    border_thin_slate = Side(border_style="thin", color="CBD5E1")
    border_med_navy = Side(border_style="medium", color="1E3A8A")
    border_thin_navy = Side(border_style="thin", color="93C5FD")

    grid_border = Border(
        left=border_thin_slate, right=border_thin_slate,
        top=border_thin_slate, bottom=border_thin_slate,
    )
    settings_header_border = Border(
        left=Side(border_style="thin", color="3B82F6"),
        right=Side(border_style="thin", color="3B82F6"),
        top=border_med_navy,
        bottom=border_thin_navy,
    )
    settings_val_border = Border(
        left=border_thin_navy, right=border_thin_navy,
        top=border_thin_navy, bottom=border_med_navy,
    )
    table_header_border = Border(
        left=Side(border_style="thin", color="475569"),
        right=Side(border_style="thin", color="475569"),
        top=border_med_navy,
        bottom=border_med_navy,
    )

    fill_navy = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_setting_blue = PatternFill(start_color="E8F1FF", end_color="E8F1FF", fill_type="solid")
    fill_active_green = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fill_inactive_red = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_memo = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    fill_table_hdr = PatternFill(start_color="1E40AF", end_color="1E40AF", fill_type="solid")
    fill_time_hdr = PatternFill(start_color="B45309", end_color="B45309", fill_type="solid")

    fill_row_odd = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_row_even = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_time_empty_odd = PatternFill(start_color="FFFDF5", end_color="FFFDF5", fill_type="solid")
    fill_time_empty_even = PatternFill(start_color="FEF9E7", end_color="FEF9E7", fill_type="solid")
    fill_time_set = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")

    fill_status_posted = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fill_status_pending = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_status_failed = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_status_skipped = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

    font_hdr = Font(name="Yu Gothic UI", size=11, bold=True, color="FFFFFF")
    font_setting_val = Font(name="Yu Gothic UI", size=11, bold=True, color="1E3A8A")
    font_active_green = Font(name="Yu Gothic UI", size=11, bold=True, color="15803D")
    font_inactive_red = Font(name="Yu Gothic UI", size=11, bold=True, color="B91C1C")
    font_memo = Font(name="Yu Gothic UI", size=9, bold=False, color="475569")

    font_no = Font(name="Yu Gothic UI", size=10, bold=True, color="64748B")
    font_body = Font(name="Yu Gothic UI", size=10, bold=False, color="0F172A")
    font_time = Font(name="Yu Gothic UI", size=10, bold=True, color="92400E")
    font_img = Font(name="Yu Gothic UI", size=10, bold=False, color="334155")
    font_posted = Font(name="Yu Gothic UI", size=10, bold=True, color="15803D")
    font_pending = Font(name="Yu Gothic UI", size=10, bold=True, color="B45309")
    font_failed = Font(name="Yu Gothic UI", size=10, bold=True, color="B91C1C")
    font_skipped = Font(name="Yu Gothic UI", size=10, bold=False, color="475569")
    font_date = Font(name="Yu Gothic UI", size=10, bold=False, color="475569")

    # ===== Row 1: テーマ設定ヘッダー =====
    for c_idx, h_text in enumerate(SETTINGS_HEADERS, 1):
        cell = ws.cell(1, c_idx, h_text)
        cell.font = font_hdr
        cell.fill = fill_navy
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = settings_header_border
    ws.row_dimensions[1].height = 28

    # ===== Row 2: テーマ設定値 =====
    active_val = settings.get("active", "有効")
    is_enabled = active_val not in ("無効", "停止", "OFF", "off", "0", "false", "FALSE")
    row2_values = [
        settings.get("time_range", "0:00-0:00"),
        settings.get("weekdays", "毎日"),
        settings.get("interval", "120~360分"),
        settings.get("mode", "1: ランダム"),
        "有効" if is_enabled else "無効",
        settings.get("memo", DEFAULT_MEMO),
    ]
    for c_idx, val in enumerate(row2_values, 1):
        cell = ws.cell(2, c_idx, val)
        cell.border = settings_val_border
        if c_idx <= 4:
            cell.fill = fill_setting_blue
            cell.font = font_setting_val
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        elif c_idx == 5:
            cell.fill = fill_active_green if is_enabled else fill_inactive_red
            cell.font = font_active_green if is_enabled else font_inactive_red
            cell.alignment = Alignment(horizontal="center", vertical="center")
        else:
            cell.fill = fill_memo
            cell.font = font_memo
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 42

    # ===== Row 3: 空行スペーサー =====
    ws.row_dimensions[3].height = 10

    # ===== Row 4: 投稿テーブルヘッダー =====
    for c_idx, h_text in enumerate(TWEET_HEADERS, 1):
        cell = ws.cell(4, c_idx, h_text)
        cell.font = font_hdr
        cell.fill = fill_time_hdr if c_idx in (3, 7) else fill_table_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = table_header_border
    ws.row_dimensions[4].height = 26

    # ===== Row 5〜max(200, len+30): データ＆事前書式行 =====
    total_rows = max(TEMPLATE_MAX_ROW, len(tweets) + 30)
    for idx in range(total_rows - 4):
        r = 5 + idx
        is_even = (r % 2 == 0)
        base_fill = fill_row_even if is_even else fill_row_odd
        time_empty_fill = fill_time_empty_even if is_even else fill_time_empty_odd

        t_item = tweets[idx] if idx < len(tweets) else None
        no_val = (t_item["no"] if t_item and t_item["no"] not in (None, "") else idx + 1) if t_item else None
        text_val = t_item["text"] if t_item else None
        pt_val = t_item["post_time"] if (t_item and t_item["post_time"]) else None
        img_val = t_item["image"] if (t_item and t_item["image"]) else None
        st_val = t_item["status"] if (t_item and t_item["status"]) else ("pending" if t_item else None)
        dt_val = t_item["posted_at"] if (t_item and t_item["posted_at"]) else None
        del_val = t_item.get("delete_time") if (t_item and t_item.get("delete_time")) else None

        # A: No
        c_no = ws.cell(r, 1, no_val)
        c_no.font = font_no
        c_no.fill = base_fill
        c_no.alignment = Alignment(horizontal="center", vertical="center")
        c_no.border = grid_border

        # B: ツイート文章
        c_txt = ws.cell(r, 2, text_val)
        c_txt.font = font_body
        c_txt.fill = base_fill
        c_txt.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_txt.border = grid_border

        # C: 投稿時間
        c_pt = ws.cell(r, 3, pt_val)
        c_pt.font = font_time
        c_pt.fill = fill_time_set if pt_val else time_empty_fill
        c_pt.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c_pt.border = grid_border

        # D: 画像パス
        c_img = ws.cell(r, 4, img_val)
        c_img.font = font_img
        c_img.fill = base_fill
        c_img.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_img.border = grid_border

        # E: ステータス
        c_st = ws.cell(r, 5, st_val)
        c_st.border = grid_border
        c_st.alignment = Alignment(horizontal="center", vertical="center")
        st_lower = str(st_val or "").strip().lower()
        if st_lower in ("posted", "投稿済み", "投稿済", "完了"):
            c_st.fill = fill_status_posted
            c_st.font = font_posted
        elif st_lower in ("pending", "未投稿"):
            c_st.fill = fill_status_pending
            c_st.font = font_pending
        elif st_lower in ("failed", "失敗", "エラー"):
            c_st.fill = fill_status_failed
            c_st.font = font_failed
        elif st_lower in ("skipped", "スキップ"):
            c_st.fill = fill_status_skipped
            c_st.font = font_skipped
        else:
            c_st.fill = base_fill
            c_st.font = font_pending

        # F: 投稿日時
        c_dt = ws.cell(r, 6, dt_val)
        c_dt.font = font_date
        c_dt.fill = base_fill
        c_dt.alignment = Alignment(horizontal="center", vertical="center")
        c_dt.border = grid_border

        # G: 削除時間 (空欄時はシート「自動削除設定」に従う / 指定時は例: 30分, 10秒, 1時間)
        c_del = ws.cell(r, 7, del_val)
        c_del.font = font_time
        c_del.fill = fill_time_set if del_val else time_empty_fill
        c_del.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c_del.border = grid_border

        if t_item and text_val and ("\n" in text_val or len(text_val) > 48):
            lines = max(text_val.count("\n") + 1, (len(text_val) // 36) + 1)
            ws.row_dimensions[r].height = min(140, max(24, lines * 16 + 6))
        else:
            ws.row_dimensions[r].height = 24

    # ===== 列幅設定 =====
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 54
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 26
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 34
    ws.column_dimensions["G"].width = 16

    # ヘッダー固定＆グリッド線表示
    ws.freeze_panes = "A5"
    ws.views.sheetView[0].showGridLines = True

    # ===== 条件付き書式（セルをDelete・ペーストしても色が消えない保護）=====
    last_r = total_rows

    # 1. 有効/無効 (E2)
    ws.conditional_formatting.add(
        "E2",
        CellIsRule(operator="equal", formula=['"無効"'], fill=fill_inactive_red, font=font_inactive_red),
    )
    ws.conditional_formatting.add(
        "E2",
        CellIsRule(operator="equal", formula=['"有効"'], fill=fill_active_green, font=font_active_green),
    )

    # 2. ステータス列 (E5:E200)
    st_rng = f"E5:E{last_r}"
    for word in ['"posted"', '"投稿済"', '"投稿済み"', '"完了"']:
        ws.conditional_formatting.add(
            st_rng,
            CellIsRule(operator="equal", formula=[word], fill=fill_status_posted, font=font_posted),
        )
    for word in ['"pending"', '"未投稿"']:
        ws.conditional_formatting.add(
            st_rng,
            CellIsRule(operator="equal", formula=[word], fill=fill_status_pending, font=font_pending),
        )
    for word in ['"failed"', '"失敗"', '"エラー"']:
        ws.conditional_formatting.add(
            st_rng,
            CellIsRule(operator="equal", formula=[word], fill=fill_status_failed, font=font_failed),
        )
    for word in ['"skipped"', '"スキップ"']:
        ws.conditional_formatting.add(
            st_rng,
            CellIsRule(operator="equal", formula=[word], fill=fill_status_skipped, font=font_skipped),
        )
    # ステータス空欄時もゼブラ背景を維持
    ws.conditional_formatting.add(
        st_rng,
        FormulaRule(formula=['AND(ISBLANK(E5),MOD(ROW(),2)=0)'], fill=fill_row_even),
    )
    ws.conditional_formatting.add(
        st_rng,
        FormulaRule(formula=['AND(ISBLANK(E5),MOD(ROW(),2)=1)'], fill=fill_row_odd),
    )

    # 3. 投稿時間列 (C5:C200): 値が入っていれば強調色、空欄なら薄いクリームゼブラ
    pt_rng = f"C5:C{last_r}"
    ws.conditional_formatting.add(
        pt_rng,
        FormulaRule(formula=['LEN(TRIM(C5))>0'], fill=fill_time_set, font=font_time),
    )
    ws.conditional_formatting.add(
        pt_rng,
        FormulaRule(formula=['AND(LEN(TRIM(C5))=0,MOD(ROW(),2)=0)'], fill=fill_time_empty_even),
    )
    ws.conditional_formatting.add(
        pt_rng,
        FormulaRule(formula=['AND(LEN(TRIM(C5))=0,MOD(ROW(),2)=1)'], fill=fill_time_empty_odd),
    )

    # 4. 本体・画像・日時・削除時間列 (A, B, D, F, G) のゼブラ保護
    for col_rng, top_cell in [(f"A5:B{last_r}", "A5"), (f"D5:D{last_r}", "D5"), (f"F5:F{last_r}", "F5")]:
        ws.conditional_formatting.add(
            col_rng,
            FormulaRule(formula=["MOD(ROW(),2)=0"], fill=fill_row_even),
        )
        ws.conditional_formatting.add(
            col_rng,
            FormulaRule(formula=["MOD(ROW(),2)=1"], fill=fill_row_odd),
        )
    del_rng = f"G5:G{last_r}"
    ws.conditional_formatting.add(del_rng, FormulaRule(formula=['LEN(TRIM(G5))>0'], fill=fill_time_set, font=font_time))
    ws.conditional_formatting.add(del_rng, FormulaRule(formula=['AND(LEN(TRIM(G5))=0,MOD(ROW(),2)=0)'], fill=fill_time_empty_even))
    ws.conditional_formatting.add(del_rng, FormulaRule(formula=['AND(LEN(TRIM(G5))=0,MOD(ROW(),2)=1)'], fill=fill_time_empty_odd))


def _apply_ai_sheet_design(ws, settings: dict, prompts: list[dict]):
    """AIポスト専用シートの紫系デザイン＆200行事前書式＋条件付き書式を適用"""
    ws.conditional_formatting._cf_rules.clear()
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))

    clear_until = max(ws.max_row, TEMPLATE_MAX_ROW)
    for r in range(1, clear_until + 1):
        for c in range(1, 8):
            cell = ws.cell(r, c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()

    border_thin_slate = Side(border_style="thin", color="CBD5E1")
    border_med_purple = Side(border_style="medium", color="4C1D95")
    border_thin_purple = Side(border_style="thin", color="C4B5FD")

    grid_border = Border(
        left=border_thin_slate, right=border_thin_slate,
        top=border_thin_slate, bottom=border_thin_slate,
    )
    hdr_border = Border(
        left=Side(border_style="thin", color="7C3AED"),
        right=Side(border_style="thin", color="7C3AED"),
        top=border_med_purple,
        bottom=border_thin_purple,
    )
    val_border = Border(
        left=border_thin_purple, right=border_thin_purple,
        top=border_thin_purple, bottom=border_med_purple,
    )

    fill_purple_dark = PatternFill(start_color="4C1D95", end_color="4C1D95", fill_type="solid")
    fill_indigo = PatternFill(start_color="312E81", end_color="312E81", fill_type="solid")
    fill_purple_soft = PatternFill(start_color="F3E8FF", end_color="F3E8FF", fill_type="solid")
    fill_indigo_soft = PatternFill(start_color="EEF2FF", end_color="EEF2FF", fill_type="solid")
    fill_active_green = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fill_inactive_red = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_memo = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    fill_table_hdr = PatternFill(start_color="5B21B6", end_color="5B21B6", fill_type="solid")
    fill_time_hdr = PatternFill(start_color="B45309", end_color="B45309", fill_type="solid")
    fill_row_odd = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_row_even = PatternFill(start_color="F5F3FF", end_color="F5F3FF", fill_type="solid")
    fill_time_empty_odd = PatternFill(start_color="FFFDF5", end_color="FFFDF5", fill_type="solid")
    fill_time_empty_even = PatternFill(start_color="FEF9E7", end_color="FEF9E7", fill_type="solid")
    fill_time_set = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")

    font_hdr = Font(name="Yu Gothic UI", size=11, bold=True, color="FFFFFF")
    font_hdr_sm = Font(name="Yu Gothic UI", size=10, bold=True, color="FFFFFF")
    font_val_purple = Font(name="Yu Gothic UI", size=11, bold=True, color="4C1D95")
    font_val_indigo = Font(name="Yu Gothic UI", size=10, bold=True, color="312E81")
    font_active_green = Font(name="Yu Gothic UI", size=10, bold=True, color="15803D")
    font_inactive_red = Font(name="Yu Gothic UI", size=10, bold=True, color="B91C1C")
    font_memo = Font(name="Yu Gothic UI", size=9, bold=False, color="475569")
    font_no = Font(name="Yu Gothic UI", size=10, bold=True, color="64748B")
    font_body = Font(name="Yu Gothic UI", size=10, bold=False, color="0F172A")
    font_time = Font(name="Yu Gothic UI", size=10, bold=True, color="92400E")
    font_img = Font(name="Yu Gothic UI", size=10, bold=False, color="334155")
    font_date = Font(name="Yu Gothic UI", size=10, bold=False, color="475569")

    # Row 1: 基本スケジュールヘッダー
    for c_idx, h_text in enumerate(AI_BASIC_HEADERS, 1):
        cell = ws.cell(1, c_idx, h_text)
        cell.font = font_hdr
        cell.fill = fill_purple_dark
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = hdr_border
    ws.row_dimensions[1].height = 26

    # Row 2: 基本スケジュール値
    mode_raw = _norm(settings.get("mode", "1: ランダム"))
    mode_val = "0: 上から順" if (mode_raw.startswith("0") or ("上" in mode_raw and "ランダム" not in mode_raw)) else "1: ランダム"
    active_val = settings.get("active", "有効")
    is_enabled = active_val not in ("無効", "停止", "OFF", "off", "0", "false", "FALSE")
    r2_vals = [
        settings.get("time_range", "0:00-0:00"),
        settings.get("weekdays", "毎日"),
        settings.get("interval", "120~360分"),
        mode_val,
        "有効" if is_enabled else "無効",
        settings.get("memo", DEFAULT_AI_MEMO),
    ]
    for c_idx, val in enumerate(r2_vals, 1):
        cell = ws.cell(2, c_idx, val)
        cell.border = val_border
        if c_idx <= 4:
            cell.fill = fill_purple_soft
            cell.font = font_val_purple
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        elif c_idx == 5:
            cell.fill = fill_active_green if is_enabled else fill_inactive_red
            cell.font = font_active_green if is_enabled else font_inactive_red
            cell.alignment = Alignment(horizontal="center", vertical="center")
        else:
            cell.fill = fill_memo
            cell.font = font_memo
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 34

    # Row 3: AIエンジン設定ヘッダー
    for c_idx, h_text in enumerate(AI_ENGINE_HEADERS, 1):
        cell = ws.cell(3, c_idx, h_text)
        cell.font = font_hdr_sm
        cell.fill = fill_indigo
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = hdr_border
    ws.row_dimensions[3].height = 28

    # Row 4: AIエンジン設定値
    r4_vals = [
        settings.get("ai_engine", "duckai"),
        settings.get("ai_model", ""),
        settings.get("ai_fallback", ""),
        "1" if str(settings.get("ai_window_link", "1")).strip() != "0" else "0",
        settings.get("ai_api_or_url", ""),
        settings.get("ai_hashtags", ""),
    ]
    for c_idx, val in enumerate(r4_vals, 1):
        cell = ws.cell(4, c_idx, val)
        cell.border = val_border
        cell.fill = fill_indigo_soft
        cell.font = font_val_indigo
        cell.alignment = Alignment(horizontal="left" if c_idx in (5, 6) else "center", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 30

    # 入力支援ドロップダウン（カンマ複数指定を妨げないようエラー停止なし）
    try:
        ws.data_validations.dataValidation.clear()
        dv_eng = DataValidation(
            type="list",
            formula1='"duckai,gemini,venice,plai,deepai,copilot,pollinations,groq,chatgpt,grok,claude,perplexity,deepseek,qwen,mistral,openrouter,ollama,lmstudio,chrome_builtin"',
            allow_blank=True,
        )
        dv_eng.errorStyle = "information"
        dv_eng.showErrorMessage = False
        ws.add_data_validation(dv_eng)
        dv_eng.add("A4")

        dv_mode = DataValidation(type="list", formula1='"1: ランダム,0: 上から順"', allow_blank=True)
        dv_mode.errorStyle = "information"
        dv_mode.showErrorMessage = False
        ws.add_data_validation(dv_mode)
        dv_mode.add("D2")

        dv_win = DataValidation(type="list", formula1='"1,0"', allow_blank=True)
        dv_win.errorStyle = "information"
        dv_win.showErrorMessage = False
        ws.add_data_validation(dv_win)
        dv_win.add("D4")
    except Exception:
        pass

    # Row 5: 利用可能AIエンジン19種(①➔②)＆カンマ複数指定ガイド
    guide_fill = PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid")
    guide_border = Border(
        left=border_thin_purple, right=border_thin_purple,
        top=border_thin_purple, bottom=border_thin_purple,
    )
    for col in range(1, 7):
        gc = ws.cell(5, col)
        gc.fill = guide_fill
        gc.border = guide_border
    ws.merge_cells("A5:F5")
    g_cell = ws.cell(5, 1, AI_ENGINE_LIST_GUIDE)
    g_cell.font = Font(name="Yu Gothic UI", size=9, bold=True, color="312E81")
    g_cell.fill = guide_fill
    g_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[5].height = 54

    # Row 6: AIプロンプト構成テーブルヘッダー（AIに「# 項目名」形式で順に送信）
    fill_profile_hdr = PatternFill(start_color="4338CA", end_color="4338CA", fill_type="solid")
    for col in range(1, 7):
        pcell = ws.cell(6, col)
        pcell.fill = fill_profile_hdr
        pcell.font = font_hdr_sm
        pcell.border = hdr_border
        pcell.alignment = Alignment(horizontal="center" if col == 1 else "left", vertical="center")
    ws.merge_cells("B6:C6")
    ws.merge_cells("D6:F6")
    ws.cell(6, 1, "プロンプト項目 (# 項目名で送信)")
    ws.cell(6, 2, "AIへ送る設定内容（ここを編集）")
    ws.cell(6, 4, "各項目の説明")
    ws.row_dimensions[6].height = 24

    # Rows 7〜: カスタム／旧15項目がある場合は項目名・内容・説明をそのまま保持し、通常時は14段構成テーブルを出力
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    font_label_dark = Font(name="Yu Gothic UI", size=10, bold=True, color="0F172A")
    font_desc_gray = Font(name="Yu Gothic UI", size=9, bold=False, color="475569")

    custom_rows = settings.get("_custom_profile_rows")
    if isinstance(custom_rows, list) and custom_rows:
        palette = [d["color"] for d in AI_PROMPT_PROFILE_DEFS]
        rows_to_write = [
            {
                "label": str(item.get("label") or "").strip(),
                "value": str(item.get("value") or ""),
                "desc": str(item.get("desc") or "").strip(),
                "color": palette[i % len(palette)],
            }
            for i, item in enumerate(custom_rows)
            if str(item.get("label") or "").strip()
        ]
    else:
        rows_to_write = [
            {
                "label": pdef["label"],
                "value": str(settings.get(pdef["key"]) if pdef["key"] in settings else pdef["default"]),
                "desc": pdef["desc"],
                "color": pdef["color"],
            }
            for pdef in AI_PROMPT_PROFILE_DEFS
        ]

    for idx, r_info in enumerate(rows_to_write):
        pr = 7 + idx
        val_str = r_info["value"]
        fill_lbl = PatternFill(start_color=r_info["color"], end_color=r_info["color"], fill_type="solid")
        for col in range(1, 7):
            c_obj = ws.cell(pr, col)
            c_obj.border = grid_border
            c_obj.fill = fill_lbl if col == 1 else fill_white
        ws.merge_cells(f"B{pr}:C{pr}")
        ws.merge_cells(f"D{pr}:F{pr}")

        c_lbl = ws.cell(pr, 1, r_info["label"])
        c_lbl.font = font_label_dark
        c_lbl.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        c_val = ws.cell(pr, 2, val_str)
        c_val.font = font_body
        c_val.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        c_dsc = ws.cell(pr, 4, r_info["desc"])
        c_dsc.font = font_desc_gray
        c_dsc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        est_lines = max(
            val_str.count("\n") + 1,
            (len(val_str) // 44) + 1,
            (len(r_info["desc"]) // 42) + 1,
            2,
        )
        ws.row_dimensions[pr].height = min(115, max(38, est_lines * 16 + 10))

    spacer_row = 7 + len(rows_to_write)
    tbl_hdr_row = spacer_row + 1
    data_start_row = tbl_hdr_row + 1

    # スペーサー
    ws.row_dimensions[spacer_row].height = 10

    # 個別テーマ・スケジュール一覧ヘッダー
    hdr_border_tbl = Border(
        left=Side(border_style="thin", color="475569"),
        right=Side(border_style="thin", color="475569"),
        top=border_med_purple,
        bottom=border_med_purple,
    )
    for c_idx, h_text in enumerate(AI_PROMPT_HEADERS, 1):
        cell = ws.cell(tbl_hdr_row, c_idx, h_text)
        cell.font = font_hdr_sm
        cell.fill = fill_time_hdr if c_idx == 3 else fill_table_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = hdr_border_tbl
    ws.row_dimensions[tbl_hdr_row].height = 26

    # プロンプト行＆事前書式
    total_rows = max(TEMPLATE_MAX_ROW + 15, len(prompts) + 45)
    for idx in range(total_rows - tbl_hdr_row):
        r = data_start_row + idx
        is_even = (r % 2 == 0)
        base_fill = fill_row_even if is_even else fill_row_odd
        time_empty_fill = fill_time_empty_even if is_even else fill_time_empty_odd

        p_item = prompts[idx] if idx < len(prompts) else None
        no_val = (p_item.get("no") if p_item and p_item.get("no") not in (None, "") else idx + 1) if p_item else None
        text_val = p_item.get("text") if p_item else None
        pt_val = p_item.get("post_time") if (p_item and p_item.get("post_time")) else None
        img_val = p_item.get("image") if (p_item and p_item.get("image")) else None
        st_val = (p_item.get("status") or "有効") if p_item else None
        dt_val = p_item.get("posted_at") if (p_item and p_item.get("posted_at")) else None

        c_no = ws.cell(r, 1, no_val)
        c_no.font = font_no
        c_no.fill = base_fill
        c_no.alignment = Alignment(horizontal="center", vertical="center")
        c_no.border = grid_border

        c_txt = ws.cell(r, 2, text_val)
        c_txt.font = font_body
        c_txt.fill = base_fill
        c_txt.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_txt.border = grid_border

        c_pt = ws.cell(r, 3, pt_val)
        c_pt.font = font_time
        c_pt.fill = fill_time_set if pt_val else time_empty_fill
        c_pt.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c_pt.border = grid_border

        c_img = ws.cell(r, 4, img_val)
        c_img.font = font_img
        c_img.fill = base_fill
        c_img.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_img.border = grid_border

        c_st = ws.cell(r, 5, st_val)
        c_st.border = grid_border
        c_st.alignment = Alignment(horizontal="center", vertical="center")
        if st_val == "無効":
            c_st.fill = fill_inactive_red
            c_st.font = font_inactive_red
        elif st_val:
            c_st.fill = fill_active_green
            c_st.font = font_active_green
        else:
            c_st.fill = base_fill
            c_st.font = font_active_green

        c_dt = ws.cell(r, 6, dt_val)
        c_dt.font = font_date
        c_dt.fill = base_fill
        c_dt.alignment = Alignment(horizontal="center", vertical="center")
        c_dt.border = grid_border

        if p_item and text_val and ("\n" in text_val or len(text_val) > 48):
            lines = max(text_val.count("\n") + 1, (len(text_val) // 36) + 1)
            ws.row_dimensions[r].height = min(140, max(24, lines * 16 + 6))
        else:
            ws.row_dimensions[r].height = 24

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 52
    ws.column_dimensions["C"].width = 28
    ws.column_dimensions["D"].width = 28
    ws.column_dimensions["E"].width = 34
    ws.column_dimensions["F"].width = 28

    ws.freeze_panes = f"A{data_start_row}"
    ws.views.sheetView[0].showGridLines = True

    last_r = total_rows
    ws.conditional_formatting.add("E2", CellIsRule(operator="equal", formula=['"無効"'], fill=fill_inactive_red, font=font_inactive_red))
    ws.conditional_formatting.add("E2", CellIsRule(operator="equal", formula=['"有効"'], fill=fill_active_green, font=font_active_green))

    st_rng = f"E{data_start_row}:E{last_r}"
    ws.conditional_formatting.add(st_rng, CellIsRule(operator="equal", formula=['"有効"'], fill=fill_active_green, font=font_active_green))
    ws.conditional_formatting.add(st_rng, CellIsRule(operator="equal", formula=['"無効"'], fill=fill_inactive_red, font=font_inactive_red))
    ws.conditional_formatting.add(st_rng, FormulaRule(formula=[f'AND(ISBLANK(E{data_start_row}),MOD(ROW(),2)=0)'], fill=fill_row_even))
    ws.conditional_formatting.add(st_rng, FormulaRule(formula=[f'AND(ISBLANK(E{data_start_row}),MOD(ROW(),2)=1)'], fill=fill_row_odd))

    pt_rng = f"C{data_start_row}:C{last_r}"
    ws.conditional_formatting.add(pt_rng, FormulaRule(formula=[f'LEN(TRIM(C{data_start_row}))>0'], fill=fill_time_set, font=font_time))
    ws.conditional_formatting.add(pt_rng, FormulaRule(formula=[f'AND(LEN(TRIM(C{data_start_row}))=0,MOD(ROW(),2)=0)'], fill=fill_time_empty_even))
    ws.conditional_formatting.add(pt_rng, FormulaRule(formula=[f'AND(LEN(TRIM(C{data_start_row}))=0,MOD(ROW(),2)=1)'], fill=fill_time_empty_odd))


def _parse_auto_delete_enabled(raw) -> int:
    s = _norm(raw).lower()
    if s in ("1", "on", "true", "有効", "はい", "yes"):
        return 1
    return 0


def _parse_auto_delete_int(raw, default: int, min_val: int = 0) -> int:
    s = _norm(raw)
    if not s:
        return default
    try:
        return max(min_val, int(float(s)))
    except Exception:
        return default


def _normalize_auto_delete_unit(raw, default: str = "分") -> str:
    s = _norm(raw).lower()
    if s in ("秒", "sec", "secs", "second", "seconds", "s"):
        return "秒"
    if s in ("時間", "時", "hour", "hours", "hr", "hrs", "h"):
        return "時間"
    if s in ("分", "min", "mins", "minute", "minutes", "m"):
        return "分"
    return default


def _read_auto_delete_settings(ws) -> list[dict]:
    rows = [dict(item) for item in DEFAULT_AUTO_DELETE_ROWS]
    if ws is None:
        return rows
    by_kind = {item["kind"]: item for item in rows}
    for r in range(2, min(ws.max_row, 20) + 1):
        act = _norm(ws.cell(r, 1).value)
        if not act:
            continue
        act_low = act.lower()
        kind = None
        if "固定" in act or act_low.startswith("fixed"):
            kind = "fixed"
        elif "ai" in act_low:
            kind = "ai"
        if not kind or kind not in by_kind:
            continue
        target = by_kind[kind]
        desc_v = str(ws.cell(r, 2).value or "").strip()
        if desc_v:
            target["description"] = desc_v
        target["enabled"] = _parse_auto_delete_enabled(ws.cell(r, 3).value)
        target["min_time"] = _parse_auto_delete_int(ws.cell(r, 4).value, target["min_time"], min_val=0)
        target["max_time"] = _parse_auto_delete_int(ws.cell(r, 5).value, target["max_time"], min_val=0)
        if target["max_time"] < target["min_time"]:
            target["max_time"] = target["min_time"]
        target["max_count"] = _parse_auto_delete_int(ws.cell(r, 6).value, target["max_count"], min_val=0)
        target["unit"] = _normalize_auto_delete_unit(ws.cell(r, 7).value, target["unit"])
    return rows


def _apply_auto_delete_sheet_design(ws, rows_data: list[dict] | None = None):
    """画像準拠の「自動削除設定」シートデザインを適用する"""
    ws.conditional_formatting._cf_rules.clear()
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))

    rows = rows_data if (isinstance(rows_data, list) and rows_data) else [dict(item) for item in DEFAULT_AUTO_DELETE_ROWS]

    thin_slate = Side(border_style="thin", color="CBD5E1")
    med_navy = Side(border_style="medium", color="1E293B")
    hdr_border = Border(left=thin_slate, right=thin_slate, top=med_navy, bottom=med_navy)
    grid_border = Border(left=thin_slate, right=thin_slate, top=thin_slate, bottom=thin_slate)

    hdr_fills = {
        1: PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid"),
        2: PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid"),
        3: PatternFill(start_color="9F1239", end_color="9F1239", fill_type="solid"),
        4: PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid"),
        5: PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid"),
        6: PatternFill(start_color="0369A1", end_color="0369A1", fill_type="solid"),
        7: PatternFill(start_color="B45309", end_color="B45309", fill_type="solid"),
    }
    cell_fills = {
        1: PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid"),
        2: PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
        3: PatternFill(start_color="FCE7F3", end_color="FCE7F3", fill_type="solid"),
        4: PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid"),
        5: PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid"),
        6: PatternFill(start_color="F0F9FF", end_color="F0F9FF", fill_type="solid"),
        7: PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"),
    }
    font_hdr = Font(name="Yu Gothic UI", size=10, bold=True, color="FFFFFF")
    font_action = Font(name="Yu Gothic UI", size=10, bold=True, color="0F172A")
    font_desc = Font(name="Yu Gothic UI", size=9, bold=False, color="334155")
    font_onoff = Font(name="Yu Gothic UI", size=10, bold=True, color="9F1239")
    font_time = Font(name="Yu Gothic UI", size=10, bold=True, color="0F766E")
    font_cnt = Font(name="Yu Gothic UI", size=10, bold=True, color="0369A1")
    font_unit = Font(name="Yu Gothic UI", size=10, bold=True, color="B45309")

    for c_idx, h_text in enumerate(AUTO_DELETE_HEADERS, 1):
        cell = ws.cell(1, c_idx, h_text)
        cell.font = font_hdr
        cell.fill = hdr_fills[c_idx]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = hdr_border
    ws.row_dimensions[1].height = 32

    for idx, item in enumerate(rows):
        r = 2 + idx
        vals = [
            item.get("action", ""),
            item.get("description", ""),
            _parse_auto_delete_enabled(item.get("enabled", 0)),
            _parse_auto_delete_int(item.get("min_time", 30), 30, 0),
            _parse_auto_delete_int(item.get("max_time", 60), 60, 0),
            _parse_auto_delete_int(item.get("max_count", 0), 0, 0),
            _normalize_auto_delete_unit(item.get("unit", "分"), "分"),
        ]
        fonts = {1: font_action, 2: font_desc, 3: font_onoff, 4: font_time, 5: font_time, 6: font_cnt, 7: font_unit}
        for c_idx, val in enumerate(vals, 1):
            cell = ws.cell(r, c_idx, val)
            cell.fill = cell_fills[c_idx]
            cell.font = fonts[c_idx]
            cell.border = grid_border
            cell.alignment = Alignment(
                horizontal="left" if c_idx == 2 else "center",
                vertical="center",
                wrap_text=True,
            )
        ws.row_dimensions[r].height = 38

    try:
        ws.data_validations.dataValidation.clear()
        dv_onoff = DataValidation(type="list", formula1='"1,0"', allow_blank=True)
        dv_onoff.errorStyle = "information"
        dv_onoff.showErrorMessage = False
        ws.add_data_validation(dv_onoff)
        dv_onoff.add("C2:C10")

        dv_unit = DataValidation(type="list", formula1='"分,秒,時間"', allow_blank=True)
        dv_unit.errorStyle = "information"
        dv_unit.showErrorMessage = False
        ws.add_data_validation(dv_unit)
        dv_unit.add("G2:G10")
    except Exception:
        pass

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 52
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 18
    ws.column_dimensions["F"].width = 22
    ws.column_dimensions["G"].width = 20
    ws.freeze_panes = "A2"
    ws.views.sheetView[0].showGridLines = True


def load_auto_delete_settings(file_path: str) -> list[dict]:
    if not file_path or not os.path.exists(file_path):
        return [dict(item) for item in DEFAULT_AUTO_DELETE_ROWS]
    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        if AUTO_DELETE_SHEET_NAME in wb.sheetnames:
            return _read_auto_delete_settings(wb[AUTO_DELETE_SHEET_NAME])
    except Exception:
        pass
    return [dict(item) for item in DEFAULT_AUTO_DELETE_ROWS]


def save_auto_delete_settings(file_path: str, rows_data: list[dict]) -> bool:
    if not file_path or not os.path.exists(file_path):
        return False
    wb = openpyxl.load_workbook(file_path)
    ws = wb[AUTO_DELETE_SHEET_NAME] if AUTO_DELETE_SHEET_NAME in wb.sheetnames else wb.create_sheet(title=AUTO_DELETE_SHEET_NAME)
    _apply_auto_delete_sheet_design(ws, rows_data)
    wb.save(file_path)
    return True


def _parse_onoff_flag_int(raw, default: int = 1) -> int:
    s = _norm(raw).lower()
    if not s:
        return default
    if any(tok in s for tok in ("0=off", "off", "false", "無効", "いいえ", "no")) or s == "0":
        return 0
    if any(tok in s for tok in ("1=on", "on", "true", "有効", "はい", "yes")) or s == "1":
        return 1
    return default


def _format_onoff_label(val) -> str:
    return "1=ON" if _parse_onoff_flag_int(val, 1) == 1 else "0=OFF"


def _parse_float_num(raw, default: float = 0.0, min_val: float = 0.0) -> float:
    s = _norm(raw)
    if not s:
        return default
    m = re.search(r"\d+(?:\.\d+)?", s)
    if not m:
        return default
    try:
        v = float(m.group(0))
        return max(min_val, v)
    except Exception:
        return default


def _format_num_cell(v: float):
    f = float(v)
    return int(f) if f.is_integer() else round(f, 2)


def _read_account_settings_sheet(ws) -> dict:
    data = dict(DEFAULT_ACCOUNT_SETTINGS)
    if ws is None:
        return data
    for r in range(1, min(ws.max_row, 50) + 1):
        label = _norm(ws.cell(r, 1).value)
        if not label:
            continue
        val_raw = ws.cell(r, 2).value
        if "画面表示" in label:
            data["show_browser"] = _parse_onoff_flag_int(val_raw, 1)
        elif "同時稼働ガード" in label:
            data["concurrent_guard"] = _parse_onoff_flag_int(val_raw, 1)
        elif "ステルス" in label or "環境整合" in label:
            data["stealth_env"] = _parse_onoff_flag_int(val_raw, 1)
        elif "起動時ウォームアップ" in label:
            data["startup_warmup"] = _parse_onoff_flag_int(val_raw, 1)
        elif "待機中ウォームアップ" in label:
            data["idle_warmup"] = _parse_onoff_flag_int(val_raw, 1)
        elif "同一AI再試行回数" in label or "再試行回数" in label:
            data["ai_same_retry_count"] = _parse_auto_delete_int(val_raw, 3, 1)
        elif "同一AI再試行" in label:
            data["ai_same_retry_enabled"] = _parse_onoff_flag_int(val_raw, 1)
        elif "スキップ時待機時間最小" in label or "待機時間最小" in label:
            data["ai_skip_wait_min"] = _parse_float_num(val_raw, 0.0, 0.0)
        elif "スキップ時待機時間最大" in label or "待機時間最大" in label:
            data["ai_skip_wait_max"] = _parse_float_num(val_raw, 0.0, 0.0)
        elif "スキップ時DB登録" in label or "DB登録" in label:
            data["ai_skip_db_enabled"] = _parse_onoff_flag_int(val_raw, 0)
        elif "NG語句チェック" in label or "ng語句チェック" in label.lower():
            data["ai_ng_check_enabled"] = _parse_onoff_flag_int(val_raw, 1)
    if data["ai_skip_wait_max"] < data["ai_skip_wait_min"]:
        data["ai_skip_wait_max"] = data["ai_skip_wait_min"]
    return data


def _apply_account_settings_sheet_design(ws, data: dict | None = None):
    """画像1準拠の「アカウント設定」シート（検知・ログアウト対策設定 ＋ AI生成・スキップ時動作設定）を描画"""
    cfg = dict(DEFAULT_ACCOUNT_SETTINGS)
    if isinstance(data, dict):
        cfg.update(data)

    ws.conditional_formatting._cf_rules.clear()
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))

    thin_slate = Side(border_style="thin", color="CBD5E1")
    med_navy = Side(border_style="medium", color="1E293B")
    med_brown = Side(border_style="medium", color="7C2D12")
    grid_border = Border(left=thin_slate, right=thin_slate, top=thin_slate, bottom=thin_slate)
    navy_hdr_border = Border(left=thin_slate, right=thin_slate, top=med_navy, bottom=med_navy)
    brown_hdr_border = Border(left=thin_slate, right=thin_slate, top=med_brown, bottom=med_brown)

    font_sec = Font(name="Yu Gothic UI", size=10, bold=True, color="FFFFFF")
    font_hdr = Font(name="Yu Gothic UI", size=10, bold=True, color="FFFFFF")
    font_lbl = Font(name="Yu Gothic UI", size=9, bold=True, color="0F172A")
    font_val = Font(name="Yu Gothic UI", size=10, bold=True, color="0F172A")
    font_desc = Font(name="Yu Gothic UI", size=9, bold=False, color="334155")

    # === Section 1: 【検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）】 ===
    fill_navy = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    fill_indigo = PatternFill(start_color="3730A3", end_color="3730A3", fill_type="solid")
    fill_slate_hdr = PatternFill(start_color="334155", end_color="334155", fill_type="solid")
    fill_det_lbl = PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid")
    fill_det_val_lav = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid")
    fill_det_val_warm = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    ws.merge_cells("A1:C1")
    for c in range(1, 4):
        cell = ws.cell(1, c)
        cell.fill = fill_navy
        cell.border = navy_hdr_border
    c_s1 = ws.cell(1, 1, "【検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）】")
    c_s1.font = font_sec
    c_s1.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26

    sec1_headers = [
        ("検知対策項目", fill_navy, "left"),
        ("設定値 (1=ON/0=OFF)", fill_indigo, "right"),
        ("機能の説明・動作仕様", fill_slate_hdr, "left"),
    ]
    for col_i, (h_txt, h_fill, h_align) in enumerate(sec1_headers, 1):
        c = ws.cell(2, col_i, h_txt)
        c.font = font_hdr
        c.fill = h_fill
        c.alignment = Alignment(horizontal=h_align, vertical="center")
        c.border = navy_hdr_border
    ws.row_dimensions[2].height = 24

    for idx, (key, label, desc) in enumerate(DETECTION_COUNTERMEASURE_DEFS):
        r = 3 + idx
        c_a = ws.cell(r, 1, label)
        c_a.font = font_lbl
        c_a.fill = fill_det_lbl
        c_a.alignment = Alignment(horizontal="left", vertical="center")
        c_a.border = grid_border

        c_b = ws.cell(r, 2, _format_onoff_label(cfg.get(key, 1)))
        c_b.font = font_val
        c_b.fill = fill_det_val_warm if idx >= 3 else fill_det_val_lav
        c_b.alignment = Alignment(horizontal="right", vertical="center")
        c_b.border = grid_border

        c_c = ws.cell(r, 3, desc)
        c_c.font = font_desc
        c_c.fill = fill_white
        c_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_c.border = grid_border
        ws.row_dimensions[r].height = 42 if idx >= 3 else 36

    ws.row_dimensions[8].height = 12

    # === Section 2: 【AI生成・スキップ時動作設定（再試行回数・スキップ時待機時間・DB登録）】 ===
    fill_brown = PatternFill(start_color="7C2D12", end_color="7C2D12", fill_type="solid")
    fill_amber_hdr = PatternFill(start_color="B45309", end_color="B45309", fill_type="solid")
    fill_amber_lbl = PatternFill(start_color="FDE68A", end_color="FDE68A", fill_type="solid")
    fill_amber_val = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_rose_val = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")

    ws.merge_cells("A9:C9")
    for c in range(1, 4):
        cell = ws.cell(9, c)
        cell.fill = fill_brown
        cell.border = brown_hdr_border
    c_s2 = ws.cell(9, 1, "【AI生成・スキップ時動作設定（再試行回数・スキップ時待機時間・DB登録）】")
    c_s2.font = font_sec
    c_s2.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[9].height = 26

    sec2_headers = [
        ("スキップ・再試行項目", fill_brown, "left"),
        ("設定値", fill_amber_hdr, "right"),
        ("機能の説明・動作仕様", fill_slate_hdr, "left"),
    ]
    for col_i, (h_txt, h_fill, h_align) in enumerate(sec2_headers, 1):
        c = ws.cell(10, col_i, h_txt)
        c.font = font_hdr
        c.fill = h_fill
        c.alignment = Alignment(horizontal=h_align, vertical="center")
        c.border = brown_hdr_border
    ws.row_dimensions[10].height = 24

    for idx, (key, label, vtype, desc) in enumerate(AI_SKIP_SETTING_DEFS):
        r = 11 + idx
        c_a = ws.cell(r, 1, label)
        c_a.font = font_lbl
        c_a.fill = fill_amber_lbl
        c_a.alignment = Alignment(horizontal="left", vertical="center")
        c_a.border = grid_border

        if vtype == "onoff":
            val_out = _format_onoff_label(cfg.get(key, DEFAULT_ACCOUNT_SETTINGS[key]))
        elif vtype == "int":
            val_out = max(1, min(20, _parse_auto_delete_int(cfg.get(key, 3), 3, 1)))
        else:
            val_out = _format_num_cell(_parse_float_num(cfg.get(key, 0.0), 0.0, 0.0))

        c_b = ws.cell(r, 2, val_out)
        c_b.font = font_val
        c_b.fill = fill_rose_val if key == "ai_ng_check_enabled" else fill_amber_val
        c_b.alignment = Alignment(horizontal="right", vertical="center")
        c_b.border = grid_border

        c_c = ws.cell(r, 3, desc)
        c_c.font = font_desc
        c_c.fill = fill_white
        c_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_c.border = grid_border
        ws.row_dimensions[r].height = 38

    try:
        ws.data_validations.dataValidation.clear()
        dv_onoff = DataValidation(type="list", formula1='"1=ON,0=OFF"', allow_blank=True)
        dv_onoff.errorStyle = "information"
        dv_onoff.showErrorMessage = False
        ws.add_data_validation(dv_onoff)
        for coord in ("B3", "B4", "B5", "B6", "B7", "B11", "B15", "B16"):
            dv_onoff.add(coord)
    except Exception:
        pass

    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 96
    ws.freeze_panes = "A3"
    ws.views.sheetView[0].showGridLines = True


def load_account_settings(file_path: str) -> dict:
    if not file_path or not os.path.exists(file_path):
        return dict(DEFAULT_ACCOUNT_SETTINGS)
    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        if ACCOUNT_SETTINGS_SHEET_NAME in wb.sheetnames:
            return _read_account_settings_sheet(wb[ACCOUNT_SETTINGS_SHEET_NAME])
    except Exception:
        pass
    return dict(DEFAULT_ACCOUNT_SETTINGS)


def save_account_settings(file_path: str, data: dict) -> bool:
    if not file_path or not os.path.exists(file_path):
        return False
    wb = openpyxl.load_workbook(file_path)
    ws = wb[ACCOUNT_SETTINGS_SHEET_NAME] if ACCOUNT_SETTINGS_SHEET_NAME in wb.sheetnames else wb.create_sheet(title=ACCOUNT_SETTINGS_SHEET_NAME)
    _apply_account_settings_sheet_design(ws, data)
    wb.save(file_path)
    return True


def _read_ai_ng_words_sheet(ws) -> list[dict]:
    if ws is None:
        return [dict(item) for item in DEFAULT_AI_NG_WORDS_ROWS]
    rows: list[dict] = []
    for r in range(2, max(ws.max_row, 2) + 1):
        word = str(ws.cell(r, 1).value or "").strip()
        memo = str(ws.cell(r, 3).value or "").strip()
        raw_en = ws.cell(r, 2).value
        if not word:
            continue
        rows.append({
            "word": word,
            "enabled": _parse_onoff_flag_int(raw_en, 1),
            "memo": memo,
        })
    return rows


def _apply_ai_ng_words_sheet_design(ws, rows_data: list[dict] | None = None):
    """画像2準拠の「AI出力NG語句」シートデザインを適用する"""
    ws.conditional_formatting._cf_rules.clear()
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))

    rows = [dict(r) for r in rows_data] if isinstance(rows_data, list) else [dict(r) for r in DEFAULT_AI_NG_WORDS_ROWS]

    thin_slate = Side(border_style="thin", color="CBD5E1")
    med_red = Side(border_style="medium", color="7F1D1D")
    hdr_border = Border(left=thin_slate, right=thin_slate, top=med_red, bottom=med_red)
    grid_border = Border(left=thin_slate, right=thin_slate, top=thin_slate, bottom=thin_slate)

    fill_red_hdr = PatternFill(start_color="991B1B", end_color="991B1B", fill_type="solid")
    fill_blue_soft = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    fill_rose_soft = PatternFill(start_color="FFF1F2", end_color="FFF1F2", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_off = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")

    font_hdr = Font(name="Yu Gothic UI", size=10, bold=True, color="FFFFFF")
    font_word = Font(name="Yu Gothic UI", size=10, bold=True, color="0F172A")
    font_onoff = Font(name="Yu Gothic UI", size=10, bold=True, color="0F172A")
    font_off = Font(name="Yu Gothic UI", size=10, bold=True, color="B91C1C")
    font_memo = Font(name="Yu Gothic UI", size=9, bold=False, color="334155")

    for c_idx, h_text in enumerate(AI_NG_WORDS_HEADERS, 1):
        c = ws.cell(1, c_idx, h_text)
        c.font = font_hdr
        c.fill = fill_red_hdr
        c.alignment = Alignment(horizontal="center" if c_idx == 2 else "left", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws.row_dimensions[1].height = 30

    total_rows = max(60, len(rows) + 25)
    for idx in range(total_rows - 1):
        r = 2 + idx
        is_even = (r % 2 == 0)
        row_bg = fill_blue_soft if is_even else fill_white
        b_bg = fill_rose_soft if is_even else fill_white
        item = rows[idx] if idx < len(rows) else None

        w_val = str(item.get("word") or "").strip() if item else None
        en_int = _parse_onoff_flag_int(item.get("enabled", 1), 1) if item else None
        en_val = ("1=ON" if en_int == 1 else "0=OFF") if item else None
        m_val = str(item.get("memo") or "").strip() if item else None

        ca = ws.cell(r, 1, w_val)
        ca.font = font_word
        ca.fill = row_bg
        ca.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ca.border = grid_border

        cb = ws.cell(r, 2, en_val)
        cb.font = font_off if (item and en_int == 0) else font_onoff
        cb.fill = fill_off if (item and en_int == 0) else b_bg
        cb.alignment = Alignment(horizontal="right", vertical="center")
        cb.border = grid_border

        cc = ws.cell(r, 3, m_val)
        cc.font = font_memo
        cc.fill = row_bg
        cc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cc.border = grid_border

        ws.row_dimensions[r].height = 24

    try:
        ws.data_validations.dataValidation.clear()
        dv = DataValidation(type="list", formula1='"1=ON,0=OFF"', allow_blank=True)
        dv.errorStyle = "information"
        dv.showErrorMessage = False
        ws.add_data_validation(dv)
        dv.add(f"B2:B{total_rows}")
    except Exception:
        pass

    ws.conditional_formatting.add(
        f"B2:B{total_rows}",
        CellIsRule(operator="equal", formula=['"0=OFF"'], fill=fill_off, font=font_off),
    )

    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 48
    ws.freeze_panes = "A2"
    ws.views.sheetView[0].showGridLines = True


def load_ai_ng_words(file_path: str) -> list[dict]:
    if not file_path or not os.path.exists(file_path):
        return [dict(item) for item in DEFAULT_AI_NG_WORDS_ROWS]
    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        if AI_NG_WORDS_SHEET_NAME in wb.sheetnames:
            return _read_ai_ng_words_sheet(wb[AI_NG_WORDS_SHEET_NAME])
    except Exception:
        pass
    return [dict(item) for item in DEFAULT_AI_NG_WORDS_ROWS]


def save_ai_ng_words(file_path: str, rows_data: list[dict]) -> bool:
    if not file_path or not os.path.exists(file_path):
        return False
    wb = openpyxl.load_workbook(file_path)
    ws = wb[AI_NG_WORDS_SHEET_NAME] if AI_NG_WORDS_SHEET_NAME in wb.sheetnames else wb.create_sheet(title=AI_NG_WORDS_SHEET_NAME)
    _apply_ai_ng_words_sheet_design(ws, rows_data)
    wb.save(file_path)
    return True


def _is_modern_theme_sheet_complete(ws) -> bool:
    if not _is_theme_settings_row(ws):
        return False
    hdrs = [_norm(ws.cell(1, c).value) for c in range(1, min(ws.max_column, 8) + 1)]
    has_mode = any("モード" in h for h in hdrs)
    has_active = any(("有効" in h or "状態" in h) for h in hdrs)
    tbl_r = _find_tweet_header_row(ws)
    return bool(has_mode and has_active and tbl_r == 4)


def _is_modern_ai_sheet_complete(ws) -> bool:
    if not _is_theme_settings_row(ws):
        return False
    hdrs = [_norm(ws.cell(1, c).value) for c in range(1, min(ws.max_column, 8) + 1)]
    has_active = any(("有効" in h or "状態" in h) for h in hdrs)
    # 最新のAIポストシートは「リトライ・スキップ行」を別シートへ分離済み（5行目=ガイド、6行目=プロンプト項目ヘッダー）
    if _has_ai_skip_control_row(ws):
        return False
    return bool(has_active and _find_ai_engine_row(ws) is not None and "プロンプト項目" in _norm(ws.cell(6, 1).value))


def _split_inline_wait_to_min_max(wait_raw: str) -> tuple[float, float]:
    s = _norm(wait_raw)
    if not s:
        return 0.0, 0.0
    mult = 1.0
    if "秒" in s:
        mult = 1.0 / 60.0
    elif "時間" in s:
        mult = 60.0
    nums = re.findall(r"\d+(?:\.\d+)?", s)
    if not nums:
        return 0.0, 0.0
    v1 = round(float(nums[0]) * mult, 2)
    v2 = round(float(nums[1]) * mult, 2) if len(nums) >= 2 else v1
    return min(v1, v2), max(v1, v2)


def migrate_workbook_to_themes(file_path: str) -> bool:
    try:
        wb = openpyxl.load_workbook(file_path)
        legacy_settings = _extract_legacy_settings(wb)
        changed = False

        # 旧シート「日常ツイート」「設定」のみ削除（「自動削除設定」「アカウント設定」「AI出力NG語句」は絶対に削除しない）
        removed_sheets = []
        for legacy_name in ("日常ツイート", "設定"):
            if legacy_name in wb.sheetnames:
                wb.remove(wb[legacy_name])
                removed_sheets.append(legacy_name)
                changed = True

        # もしテーマ系シートが1つも無い場合はデフォルト「テーマ1」を作成
        content_sheets = [s for s in wb.sheetnames if _norm(s) not in LEGACY_IGNORED_SHEETS]
        if not content_sheets:
            wb.create_sheet(title="テーマ1")
            changed = True

        migrated_ai_skip_seed: dict = {}
        migrated_inline_ng_words: list[str] = []

        # 既存の最新フォーマットシートはそのまま保護し、古いシートや欠損シートだけ安全に補完する
        processed_themes = []
        has_ai_sheet = False
        for s_name in list(wb.sheetnames):
            if _norm(s_name) in LEGACY_IGNORED_SHEETS:
                continue
            ws = wb[s_name]
            if _is_ai_sheet(ws, s_name):
                has_ai_sheet = True
                if _is_modern_ai_sheet_complete(ws):
                    processed_themes.append(f"{s_name}[AI:保持]")
                    continue
                had_inline_skip = _has_ai_skip_control_row(ws)
                ai_settings, prompts = _read_ai_sheet_data(ws, legacy_settings)
                if had_inline_skip:
                    migrated_ai_skip_seed["ai_same_retry_enabled"] = 0 if str(ai_settings.get("ai_same_retry_enabled", "1")).strip() == "0" else 1
                    try:
                        migrated_ai_skip_seed["ai_same_retry_count"] = max(1, min(10, int(float(ai_settings.get("ai_same_retry_count") or 3))))
                    except Exception:
                        migrated_ai_skip_seed["ai_same_retry_count"] = 3
                    mn_w, mx_w = _split_inline_wait_to_min_max(ai_settings.get("ai_skip_wait_range", ""))
                    migrated_ai_skip_seed["ai_skip_wait_min"] = mn_w
                    migrated_ai_skip_seed["ai_skip_wait_max"] = mx_w
                    migrated_ai_skip_seed["ai_skip_db_enabled"] = 0 if str(ai_settings.get("ai_skip_db_enabled", "0")).strip() == "0" else 1
                    raw_inline_ng = str(ai_settings.get("ai_ng_words") or "").strip()
                    if raw_inline_ng:
                        for tok in re.split(r"[,、\n]+", raw_inline_ng):
                            t = tok.strip()
                            if t and t not in migrated_inline_ng_words:
                                migrated_inline_ng_words.append(t)
                _apply_ai_sheet_design(ws, ai_settings, prompts)
                changed = True
                processed_themes.append(f"{s_name}[AI:{len(prompts)}件]")
            else:
                if _is_modern_theme_sheet_complete(ws):
                    processed_themes.append(f"{s_name}[保持]")
                    continue
                settings, tweets = _read_existing_sheet_data(ws, legacy_settings)
                _apply_theme_sheet_design(ws, settings, tweets)
                changed = True
                processed_themes.append(f"{s_name}({len(tweets)}件)")

        # AIポストシートがまだ無ければ、デフォルトシート（初期値: 無効）を自動追加
        if not has_ai_sheet:
            ai_title = "AIポスト"
            ws_ai = wb.create_sheet(title=ai_title)
            default_ai_st = {
                "time_range": "0:00-0:00",
                "weekdays": "毎日",
                "interval": "120~360分",
                "mode": "1: ランダム",
                "active": "無効",
                "memo": DEFAULT_AI_MEMO,
                "ai_engine": "duckai",
                "ai_model": "",
                "ai_fallback": "",
                "ai_window_link": "1",
                "ai_api_or_url": "",
                "ai_hashtags": "",
            }
            sample_prompts = [
                {"no": 1, "text": "読者の共感を呼ぶ自然なXポストを1件作成してください。", "post_time": "", "image": "", "status": "有効", "posted_at": ""},
            ]
            _apply_ai_sheet_design(ws_ai, default_ai_st, sample_prompts)
            changed = True
            processed_themes.append(f"{ai_title}[AI:新規追加]")

        # アカウント設定シート（検知・ログアウト対策 ＋ AI生成・スキップ時動作設定）が無ければ追加、または旧シートの不足セクションを補完
        if ACCOUNT_SETTINGS_SHEET_NAME not in wb.sheetnames:
            ws_acc = wb.create_sheet(title=ACCOUNT_SETTINGS_SHEET_NAME)
            acc_cfg = dict(DEFAULT_ACCOUNT_SETTINGS)
            acc_cfg.update(migrated_ai_skip_seed)
            _apply_account_settings_sheet_design(ws_acc, acc_cfg)
            changed = True
            processed_themes.append(f"{ACCOUNT_SETTINGS_SHEET_NAME}[新規追加]")
        else:
            ws_acc = wb[ACCOUNT_SETTINGS_SHEET_NAME]
            has_skip_sec = any(
                "スキップ" in _norm(ws_acc.cell(rr, 1).value) or "同一AI再試行" in _norm(ws_acc.cell(rr, 1).value)
                for rr in range(1, min(ws_acc.max_row, 30) + 1)
            )
            if not has_skip_sec:
                acc_cfg = _read_account_settings_sheet(ws_acc)
                acc_cfg.update(migrated_ai_skip_seed)
                _apply_account_settings_sheet_design(ws_acc, acc_cfg)
                changed = True
                processed_themes.append(f"{ACCOUNT_SETTINGS_SHEET_NAME}[スキップ欄追加]")

        # AI出力NG語句シートが無ければ画像準拠の初期設定で自動追加
        if AI_NG_WORDS_SHEET_NAME not in wb.sheetnames:
            ws_ng = wb.create_sheet(title=AI_NG_WORDS_SHEET_NAME)
            ng_rows = [dict(r) for r in DEFAULT_AI_NG_WORDS_ROWS]
            existing_words = {r["word"] for r in ng_rows}
            for w_tok in migrated_inline_ng_words:
                if w_tok not in existing_words:
                    ng_rows.append({"word": w_tok, "enabled": 1, "memo": "旧AIポストシートから移行"})
                    existing_words.add(w_tok)
            _apply_ai_ng_words_sheet_design(ws_ng, ng_rows)
            changed = True
            processed_themes.append(f"{AI_NG_WORDS_SHEET_NAME}[新規追加]")
        elif migrated_inline_ng_words:
            ws_ng = wb[AI_NG_WORDS_SHEET_NAME]
            cur_ng_rows = _read_ai_ng_words_sheet(ws_ng)
            existing_words = {r["word"] for r in cur_ng_rows}
            added_ng = False
            for w_tok in migrated_inline_ng_words:
                if w_tok not in existing_words:
                    cur_ng_rows.append({"word": w_tok, "enabled": 1, "memo": "旧AIポストシートから移行"})
                    existing_words.add(w_tok)
                    added_ng = True
            if added_ng:
                _apply_ai_ng_words_sheet_design(ws_ng, cur_ng_rows)
                changed = True
                processed_themes.append(f"{AI_NG_WORDS_SHEET_NAME}[語句移行]")

        # 自動削除設定シートがまだ無ければ画像準拠の初期設定で自動追加
        if AUTO_DELETE_SHEET_NAME not in wb.sheetnames:
            ws_del = wb.create_sheet(title=AUTO_DELETE_SHEET_NAME)
            _apply_auto_delete_sheet_design(ws_del, DEFAULT_AUTO_DELETE_ROWS)
            changed = True
            processed_themes.append(f"{AUTO_DELETE_SHEET_NAME}[新規追加]")

        if changed:
            wb.save(file_path)
            rem_info = f" / 削除シート: {', '.join(removed_sheets)}" if removed_sheets else ""
            print(f"✅ テーマ最適化完了: {os.path.basename(file_path)} [{', '.join(processed_themes)}{rem_info}]")
        return True
    except Exception as e:
        print(f"⚠️ Excel更新エラー ({os.path.basename(file_path)}): {e}")
        return False


def main():
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    onedrive_desktop = os.path.join(os.path.expanduser("~"), "OneDrive", "Desktop")
    onedrive_jp = os.path.join(os.path.expanduser("~"), "OneDrive", "デスクトップ")

    candidate_dirs = [
        ".",
        os.path.join(desktop, "X_BOT_配布用(Python不要)"),
        os.path.join(onedrive_desktop, "X_BOT_配布用(Python不要)"),
        os.path.join(onedrive_jp, "X_BOT_配布用(Python不要)"),
        r"C:\Users\PC_User\Desktop\X_BOT_配布用(Python不要)",
        r"C:\Users\PC_User\Desktop\X_BOT",
    ]

    visited = set()
    for d in candidate_dirs:
        if not d or not os.path.exists(d):
            continue
        abs_d = os.path.abspath(d)
        if abs_d in visited:
            continue
        visited.add(abs_d)

        for xlsx in glob.glob(os.path.join(abs_d, "*.xlsx")):
            fname = os.path.basename(xlsx)
            if "アカウント情報" in fname or "dm_targets" in fname or fname.startswith("~$"):
                continue
            migrate_workbook_to_themes(xlsx)


def _find_theme_section_bounds(lines: list[str]) -> tuple[int | None, int, str]:
    sec_start: int | None = None
    sec_end: int = len(lines)
    sec_heading: str = "## 5. 発信テーマ"
    start_num: int | None = None

    start_re = re.compile(
        r"^(?:#{1,3}\s*)?(?:(\d+)[\.．\)]\s*)?(?:発信テーマ|投稿テーマ|テーマ一覧)(?:[\s（(].*)?$"
    )
    end_md_re = re.compile(r"^#{1,2}\s+\d+[\.．\)]\s*")
    end_num_re = re.compile(r"^(\d+)[\.．\)]\s*\S")

    for i, ln in enumerate(lines):
        st = unicodedata.normalize("NFKC", ln).strip()
        if not st:
            continue
        if sec_start is None:
            m_st = start_re.match(st)
            if m_st:
                sec_start = i
                sec_heading = ln.strip()
                if m_st.group(1):
                    try:
                        start_num = int(m_st.group(1))
                    except Exception:
                        start_num = None
                continue
        else:
            if end_md_re.match(st):
                sec_end = i
                break
            if start_num is not None:
                m_en = end_num_re.match(st)
                if m_en:
                    try:
                        if int(m_en.group(1)) == start_num + 1:
                            sec_end = i
                            break
                    except Exception:
                        pass
    return sec_start, sec_end, sec_heading


def _clean_theme_category_title(title: str) -> str:
    s = unicodedata.normalize("NFKC", str(title or "")).strip()
    s = re.sub(r"^#{1,4}\s*", "", s)
    s = re.sub(r"^(?:【([^】]+)】|\[([^\]]+)\])$", lambda m: (m.group(1) or m.group(2) or "").strip(), s)
    s = re.sub(r"^[■□◆◇▼●◎★☆①-⑳]\s*", "", s)
    s = re.sub(r"^(?:テーマ|カテゴリ|カテゴリー|パターン)\s*[A-Za-z0-9０-９一-十]+\s*[:：\.．\)）\s]\s*", "", s)
    s = re.sub(r"^第\s*\d+\s*(?:回|章|部|弾)\s*[:：\.．\s]*", "", s)
    s = re.sub(r"^[A-Za-z][\.．:：\)\]、]\s*", "", s)
    s = re.sub(r"^[A-Za-z]\s+(?=\S)", "", s)
    s = re.sub(r"^\d+[\.．:：\)]\s*", "", s)
    return s.strip() or str(title or "").strip()


def _looks_like_flat_theme_lines(lines: list[str]) -> bool:
    clean = [ln.strip() for ln in lines if ln.strip()]
    if len(clean) < 3:
        return False
    sent_end = sum(1 for ln in clean if ln.endswith(("。", "！", "？", ".", "!", "?")))
    avg_len = sum(len(ln) for ln in clean) / max(len(clean), 1)
    return (sent_end <= len(clean) * 0.4) and (avg_len <= 45)


def _extract_category_letter(raw_heading: str, cat_index: int) -> str:
    s = unicodedata.normalize("NFKC", str(raw_heading or "")).strip()
    s = re.sub(r"^#{1,4}\s*", "", s).strip()
    m = re.match(r"^(?:テーマ|カテゴリ|カテゴリー|パターン)?\s*([A-Za-z])(?:[\.．:：\)\]、\s]|$)", s)
    if m:
        return m.group(1).upper()
    return chr(ord("A") + (cat_index % 26))


def parse_interleaved_themes_with_slots(raw_text: str) -> tuple[list[dict], list[dict]]:
    """
    様々な書式のテーマ一覧を柔軟に解析し、(categories, ordered_entries) を返す。
    ordered_entries の各要素:
      {"slot": "A1", "category": "...", "topic": "...", "text": "【今回の発信テーマ】..."}
    ・例:
      A. 飛田新地の基礎知識
      飛田新地とはどのような場所なのか   -> A1
      飛田新地の歴史                     -> A2
    """
    src = str(raw_text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not src:
        return [], []

    lines = src.split("\n")
    sec_start, sec_end, _ = _find_theme_section_bounds(lines)
    target_lines = lines[sec_start + 1:sec_end] if sec_start is not None else lines

    non_empty = [ln.strip() for ln in target_lines if ln.strip()]
    if len(non_empty) >= 2:
        first_norm = unicodedata.normalize("NFKC", non_empty[0]).strip().lstrip("#").strip()
        if first_norm in ("発信テーマ", "投稿テーマ", "投稿テーマ（切り口）", "テーマ一覧", "テーマ"):
            idx_first = next((i for i, l in enumerate(target_lines) if l.strip()), 0)
            target_lines = target_lines[idx_first + 1:]

    categories: list[dict] = []
    current_cat: dict | None = None
    last_num_bullet = 0

    heading_md_re = re.compile(r"^#{1,4}\s+(.+)$")
    heading_alpha_re = re.compile(r"^([A-Za-z][\.．:：\)\]、]\s*\S.+)$")
    heading_alpha_sp_re = re.compile(r"^([A-Z])\s+(\S.+)$")
    heading_alpha_jp_re = re.compile(r"^([A-Z])\s+([^\x00-\x7F].*)$")
    heading_bracket_re = re.compile(r"^(?:【([^】]+)】|\[([^\]]+)\])$")
    heading_symbol_re = re.compile(r"^[■□◆◇▼●◎★☆①-⑳]\s*(.+)$")
    heading_named_re = re.compile(r"^(?:(?:テーマ|カテゴリ|カテゴリー|パターン)\s*[A-Za-z0-9]+\s*[:：\.．\)）\s]\s*\S.+|第\s*\d+\s*(?:回|章|部|弾)\s*[:：\.．\s]*\S.+)$")
    bullet_re = re.compile(r"^\s*(?:[-*・•▪▫◦]|(\d+)[\.．\)])\s*(.+)$")
    num_only_re = re.compile(r"^\s*(\d+)[\.．\)]\s*(.+)$")
    num_section_re = re.compile(r"^(\d+)[\.．\)]\s*\S")

    norm_lines = [unicodedata.normalize("NFKC", ln).strip() for ln in target_lines if ln.strip()]
    alpha_sp_letters = {
        m.group(1) for nl in norm_lines for m in [heading_alpha_sp_re.match(nl)] if m
    }
    allow_alpha_space = ("A" in alpha_sp_letters and "B" in alpha_sp_letters)

    has_explicit_cat = any(
        heading_md_re.match(nl)
        or heading_alpha_re.match(nl)
        or (allow_alpha_space and heading_alpha_sp_re.match(nl))
        or heading_alpha_jp_re.match(nl)
        or heading_bracket_re.match(nl)
        or heading_symbol_re.match(nl)
        or heading_named_re.match(nl)
        for nl in norm_lines
    )
    use_numbered_as_cat = False
    if not has_explicit_cat:
        num_indices = [i for i, nl in enumerate(norm_lines) if num_only_re.match(nl)]
        if len(num_indices) >= 2:
            has_child_between = any(
                (i2 - i1) > 1 for i1, i2 in zip(num_indices, num_indices[1:])
            ) or (num_indices[-1] < len(norm_lines) - 1)
            if has_child_between:
                use_numbered_as_cat = True

    def _start_cat(raw_head: str, cleaned_title: str) -> dict:
        cat_obj = {
            "title": cleaned_title,
            "slot_letter": _extract_category_letter(raw_head, len(categories)),
            "items": [],
        }
        categories.append(cat_obj)
        return cat_obj

    for ln in target_lines:
        st_raw = ln.strip()
        if not st_raw:
            continue
        st = unicodedata.normalize("NFKC", st_raw)

        if sec_start is not None:
            m_num_sec = num_section_re.match(st)
            if m_num_sec and current_cat is not None and len(categories) >= 2:
                sec_num = int(m_num_sec.group(1))
                if sec_num >= 6 and sec_num != last_num_bullet + 1:
                    break

        m_md = heading_md_re.match(st)
        m_alpha = heading_alpha_re.match(st)
        m_alpha_sp = heading_alpha_sp_re.match(st) if allow_alpha_space else heading_alpha_jp_re.match(st)
        m_brk = heading_bracket_re.match(st)
        m_sym = heading_symbol_re.match(st)
        m_named = heading_named_re.match(st)
        m_num = num_only_re.match(st) if use_numbered_as_cat else None
        m_bul = bullet_re.match(unicodedata.normalize("NFKC", ln))

        if m_md:
            raw_h = m_md.group(1).strip()
            current_cat = _start_cat(raw_h, _clean_theme_category_title(raw_h))
            last_num_bullet = 0
        elif m_alpha and not m_bul:
            raw_h = m_alpha.group(1).strip()
            current_cat = _start_cat(raw_h, _clean_theme_category_title(raw_h))
            last_num_bullet = 0
        elif m_alpha_sp and not m_bul:
            current_cat = _start_cat(st, _clean_theme_category_title(st))
            last_num_bullet = 0
        elif m_brk and not m_bul:
            inner_b = (m_brk.group(1) or m_brk.group(2) or "").strip()
            if inner_b not in ("今回の発信テーマ", "今回の切り口・トピック"):
                current_cat = _start_cat(inner_b, _clean_theme_category_title(inner_b))
                last_num_bullet = 0
        elif m_sym and not m_bul:
            raw_h = m_sym.group(1).strip()
            current_cat = _start_cat(raw_h, _clean_theme_category_title(raw_h))
            last_num_bullet = 0
        elif m_named and not m_bul:
            current_cat = _start_cat(st, _clean_theme_category_title(st))
            last_num_bullet = 0
        elif m_num:
            raw_h = m_num.group(2).strip()
            current_cat = _start_cat(st, _clean_theme_category_title(raw_h))
            last_num_bullet = 0
        elif m_bul and current_cat is not None:
            if m_bul.group(1):
                try:
                    last_num_bullet = int(m_bul.group(1))
                except Exception:
                    pass
            item_txt = m_bul.group(2).strip()
            if item_txt:
                current_cat["items"].append(item_txt)
        elif current_cat is not None and not st.startswith("#"):
            if _clean_theme_category_title(st_raw) != current_cat["title"] or current_cat["items"]:
                current_cat["items"].append(st_raw)
            last_num_bullet = 0

    if not categories:
        explicit_bullets: list[str] = []
        plain_items: list[str] = []
        for ln in target_lines:
            st_raw = ln.strip()
            if not st_raw:
                continue
            m_bul = bullet_re.match(unicodedata.normalize("NFKC", ln))
            if m_bul:
                val = m_bul.group(2).strip()
                if val:
                    explicit_bullets.append(val)
            else:
                plain_items.append(st_raw)

        flat_vals = explicit_bullets if len(explicit_bullets) >= 2 else (
            plain_items if _looks_like_flat_theme_lines(plain_items) else []
        )
        if flat_vals:
            return [], [
                {
                    "slot": f"#{i + 1}",
                    "category": v,
                    "topic": "",
                    "text": f"【今回の発信テーマ】\n{v}",
                }
                for i, v in enumerate(flat_vals)
            ]
        return [], []

    max_len = max((len(c["items"]) for c in categories), default=0)
    interleaved: list[dict] = []
    if max_len == 0:
        for c in categories:
            interleaved.append({
                "slot": c["slot_letter"],
                "category": c["title"],
                "topic": "",
                "text": f"【今回の発信テーマ】\n{c['title']}",
            })
        return categories, interleaved

    for round_idx in range(max_len):
        for c in categories:
            items = c["items"]
            slot_lbl = f"{c['slot_letter']}{round_idx + 1}"
            if not items:
                if round_idx == 0:
                    interleaved.append({
                        "slot": c["slot_letter"],
                        "category": c["title"],
                        "topic": "",
                        "text": f"【今回の発信テーマ】\n{c['title']}",
                    })
            elif round_idx < len(items):
                topic_txt = items[round_idx]
                interleaved.append({
                    "slot": slot_lbl,
                    "category": c["title"],
                    "topic": topic_txt,
                    "text": f"【今回の発信テーマ】{c['title']}\n【今回の切り口・トピック】{topic_txt}",
                })
    return categories, interleaved


def parse_interleaved_themes_text(raw_text: str) -> tuple[list[dict], list[str]]:
    """
    様々な書式のテーマ一覧を柔軟に解析し、(categories, ordered_prompts) を返す。
    単一テーマの説明文（1〜2行の通常文章など）の場合は ([], []) を返す。
    """
    categories, entries = parse_interleaved_themes_with_slots(raw_text)
    return categories, [e["text"] for e in entries]



def replace_theme_section_in_prompt(raw_prompt: str) -> tuple[str, bool]:
    """
    共通【プロンプト】内の「## 5. 発信テーマ」（または「5. 発信テーマ」）〜次のセクション直前を、
    個別行で渡す運用向けの1行指示へ置き換える。
    """
    src = str(raw_prompt or "").replace("\r\n", "\n").replace("\r", "\n")
    if not src.strip():
        return src, False
    lines = src.split("\n")
    sec_start, sec_end, sec_heading = _find_theme_section_bounds(lines)
    if sec_start is None:
        return src, False

    replacement = [
        sec_heading,
        "",
        "毎回あわせて指定される【今回の発信テーマ】および【今回の切り口・トピック】1つのみに沿って投稿を1件作成してください。",
        "",
    ]
    new_lines = lines[:sec_start] + replacement + lines[sec_end:]
    return "\n".join(new_lines).strip(), True


if __name__ == "__main__":
    main()
