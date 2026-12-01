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
TWEET_HEADERS = ["No", "ツイート文章", "投稿時間", "画像パス", "ステータス", "投稿日時"]

AI_BASIC_HEADERS = ["実行時間", "曜日", "ポスト間隔", "投稿モード", "有効/無効", "メモ"]
AI_ENGINE_HEADERS = [
    "AIエンジン",
    "AIモデル名(空欄=既定モデル自動)",
    "AIフォールバック候補(空欄=自動切替/off=切替なし)",
    "AI専用ウィンドウ連携(1=ON/0=OFF)",
    "AI APIキー / 接続URL",
    "ハッシュタグ(半角#出力 / ,複数時は順番)",
]
AI_PROMPT_HEADERS = ["No", "AIプロンプト / 個別テーマ指示（空欄時は上の作成手順を使用）", "投稿時間", "画像パス", "有効/無効", "最終生成日時"]
DEFAULT_AI_MEMO = "例: フレンドリーで共感されやすい口調・絵文字1〜2個・ハッシュタグは1個まで（カンマ区切りでエンジン・モデル・API複数指定＆失敗時自動切替に対応）"
AI_ENGINE_LIST_GUIDE = (
    "【ログイン不要(優先): duckai / talkai / deepai / venice】｜【API・要ログイン(14種): groq / gemini / "
    "chatgpt / grok / claude / copilot / perplexity / deepseek / qwen / mistral / openrouter / ollama / lmstudio / chrome_builtin】\n"
    "【カンマ(,)複数指定・自動切替】例) エンジン: duckai, talkai, deepai ／ 失敗時はログイン不要サイト優先で自動切替"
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


def _is_ai_sheet(ws, sheet_name: str = "") -> bool:
    name = _norm(sheet_name or getattr(ws, "title", ""))
    a3 = _norm(ws.cell(3, 1).value)
    if "AIエンジン" in a3:
        return True
    if name.lower().startswith("aiポスト") or name.lower() == "ai":
        return True
    return False


def _is_theme_settings_row(ws) -> bool:
    a1 = _norm(ws.cell(1, 1).value)
    b1 = _norm(ws.cell(1, 2).value)
    c1 = _norm(ws.cell(1, 3).value)
    return "実行時間" in a1 and ("曜日" in b1 or "間隔" in c1)


def _find_tweet_header_row(ws) -> int | None:
    max_scan = min(35, max(ws.max_row, 1))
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
    }
    for d in AI_PROMPT_PROFILE_DEFS:
        settings[d["key"]] = d["default"]

    if _is_theme_settings_row(ws):
        t_range = _norm(ws.cell(2, 1).value)
        wk = _norm(ws.cell(2, 2).value)
        iv = _norm(ws.cell(2, 3).value)
        c4_hdr = _norm(ws.cell(1, 4).value)
        if "有効" in c4_hdr:
            act = _norm(ws.cell(2, 4).value)
            memo = str(ws.cell(2, 5).value or "").strip()
        else:
            md = _norm(ws.cell(2, 4).value)
            if md:
                if md.startswith("0") or ("上" in md and "ランダム" not in md):
                    settings["mode"] = "0: 上から順"
                elif md.startswith("1") or "ランダム" in md:
                    settings["mode"] = "1: ランダム"
                else:
                    settings["mode"] = md
            act = _norm(ws.cell(2, 5).value)
            memo = str(ws.cell(2, 6).value or "").strip()
        if t_range:
            settings["time_range"] = t_range
        if wk:
            settings["weekdays"] = wk
        if iv:
            settings["interval"] = iv
        if act:
            settings["active"] = "無効" if act in ("無効", "停止", "OFF", "off", "0", "false", "FALSE") else "有効"
        if memo:
            settings["memo"] = memo

    a3 = _norm(ws.cell(3, 1).value)
    if "AIエンジン" in a3:
        eng = _norm(ws.cell(4, 1).value).lower()
        if eng:
            settings["ai_engine"] = eng
        settings["ai_model"] = str(ws.cell(4, 2).value or "").strip()
        settings["ai_fallback"] = str(ws.cell(4, 3).value or "").strip()
        raw_win = _norm(ws.cell(4, 4).value).lower()
        if raw_win in ("0", "off", "false", "無効", "no"):
            settings["ai_window_link"] = "0"
        elif raw_win:
            settings["ai_window_link"] = "1"
        settings["ai_api_or_url"] = str(ws.cell(4, 5).value or "").strip()
        settings["ai_hashtags"] = str(ws.cell(4, 6).value or "").strip()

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
    })

    header_row = _find_tweet_header_row(ws) or (7 + len(AI_PROMPT_PROFILE_DEFS) + 1)
    profile_scan_end = min(ws.max_row, max(header_row - 1, 6), 30)
    legacy_extras: dict[str, str] = {}
    for r in range(6, profile_scan_end + 1):
        raw_lbl = _norm(ws.cell(r, 1).value).lstrip("#").strip()
        if not raw_lbl:
            continue
        lbl_sp = re.sub(r"\s+", " ", raw_lbl)
        target_key = label_to_key.get(raw_lbl) or label_to_key.get(lbl_sp)
        if not target_key:
            stripped = re.sub(r"^\d+[\.．\s]*", "", lbl_sp).strip()
            target_key = label_to_key.get(stripped)
        if target_key:
            val = ws.cell(r, 2).value
            val_s = "" if val is None else str(val)
            if target_key.startswith("_legacy_"):
                legacy_extras[target_key] = val_s
            else:
                settings[target_key] = val_s

    def _append_unique(dest_key: str, extra_val: str, prefix_tag: str = ""):
        ev = str(extra_val or "").strip()
        if not ev:
            return
        cur = str(settings.get(dest_key) or "").strip()
        if ev in cur:
            return
        block = f"{prefix_tag}\n{ev}".strip() if prefix_tag else ev
        settings[dest_key] = f"{cur}\n\n{block}".strip() if cur else block

    _append_unique("ai_knowledge", legacy_extras.get("_legacy_ai_usp", ""), "[強み・USP]")
    _append_unique("ai_post_conditions", legacy_extras.get("_legacy_ai_post_angle", ""))
    _append_unique("ai_ng_rules", legacy_extras.get("_legacy_ai_accuracy", ""))
    ex_legacy = str(legacy_extras.get("_legacy_ai_examples", "") or "").strip()
    if ex_legacy and _norm(ex_legacy) != _norm(LEGACY_DEFAULT_EXAMPLES):
        _append_unique("ai_tone_rules", ex_legacy, "[お手本サンプル]")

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

    has_theme_banner = _is_theme_settings_row(ws)
    if has_theme_banner:
        t_range = _norm(ws.cell(2, 1).value)
        wk = _norm(ws.cell(2, 2).value)
        iv = _norm(ws.cell(2, 3).value)
        md = _norm(ws.cell(2, 4).value)
        act = _norm(ws.cell(2, 5).value)
        memo = str(ws.cell(2, 6).value or "").strip()

        if t_range:
            settings["time_range"] = t_range
        if wk:
            settings["weekdays"] = wk
        if iv:
            settings["interval"] = iv
        if md:
            if md.startswith("0") or ("上" in md and "ランダム" not in md):
                settings["mode"] = "0: 上から順"
            elif md.startswith("1") or "ランダム" in md:
                settings["mode"] = "1: ランダム"
            else:
                settings["mode"] = md
        if act:
            settings["active"] = "無効" if act in ("無効", "停止", "OFF", "off", "0", "false", "FALSE") else "有効"
        if memo:
            settings["memo"] = memo

    header_row = _find_tweet_header_row(ws)
    tweets: list[dict] = []

    if header_row is not None:
        col_map = {"no": None, "text": None, "post_time": None, "image": None, "status": None, "posted_at": None}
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
        for c in range(1, 8):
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
        cell.fill = fill_time_hdr if c_idx == 3 else fill_table_hdr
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
    ws.column_dimensions["F"].width = 38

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

    # 4. 本体・画像・日時列 (A, B, D, F) のゼブラ保護
    for col_rng, top_cell in [(f"A5:B{last_r}", "A5"), (f"D5:D{last_r}", "D5"), (f"F5:F{last_r}", "F5")]:
        ws.conditional_formatting.add(
            col_rng,
            FormulaRule(formula=["MOD(ROW(),2)=0"], fill=fill_row_even),
        )
        ws.conditional_formatting.add(
            col_rng,
            FormulaRule(formula=["MOD(ROW(),2)=1"], fill=fill_row_odd),
        )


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
            formula1='"duckai,talkai,deepai,venice,groq,gemini,chatgpt,grok,claude,copilot,perplexity,deepseek,qwen,mistral,openrouter,ollama,lmstudio,chrome_builtin"',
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

    # Row 5: 利用可能AIエンジン18種＆カンマ複数指定ガイド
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
    ws.row_dimensions[5].height = 42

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

    # Rows 7〜20: 14段構成テーブル（導入文 〜 出力ルール、AIへ渡す順番通り）
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    font_label_dark = Font(name="Yu Gothic UI", size=10, bold=True, color="0F172A")
    font_desc_gray = Font(name="Yu Gothic UI", size=9, bold=False, color="475569")
    for idx, pdef in enumerate(AI_PROMPT_PROFILE_DEFS):
        pr = 7 + idx
        val_str = str(settings.get(pdef["key"]) if pdef["key"] in settings else pdef["default"])
        fill_lbl = PatternFill(start_color=pdef["color"], end_color=pdef["color"], fill_type="solid")
        for col in range(1, 7):
            c_obj = ws.cell(pr, col)
            c_obj.border = grid_border
            c_obj.fill = fill_lbl if col == 1 else fill_white
        ws.merge_cells(f"B{pr}:C{pr}")
        ws.merge_cells(f"D{pr}:F{pr}")

        c_lbl = ws.cell(pr, 1, pdef["label"])
        c_lbl.font = font_label_dark
        c_lbl.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        c_val = ws.cell(pr, 2, val_str)
        c_val.font = font_body
        c_val.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        c_dsc = ws.cell(pr, 4, pdef["desc"])
        c_dsc.font = font_desc_gray
        c_dsc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        est_lines = max(
            val_str.count("\n") + 1,
            (len(val_str) // 44) + 1,
            (len(pdef["desc"]) // 42) + 1,
            2,
        )
        ws.row_dimensions[pr].height = min(115, max(38, est_lines * 16 + 10))

    spacer_row = 7 + len(AI_PROMPT_PROFILE_DEFS)
    tbl_hdr_row = spacer_row + 1
    data_start_row = tbl_hdr_row + 1

    # Row 21: スペーサー
    ws.row_dimensions[spacer_row].height = 10

    # Row 22: 個別テーマ・スケジュール一覧ヘッダー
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

    # Row 23〜215: プロンプト行＆事前書式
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


def migrate_workbook_to_themes(file_path: str) -> bool:
    try:
        wb = openpyxl.load_workbook(file_path)
        legacy_settings = _extract_legacy_settings(wb)

        # 旧シート「日常ツイート」「設定」を削除
        removed_sheets = []
        for legacy_name in ("日常ツイート", "設定"):
            if legacy_name in wb.sheetnames:
                wb.remove(wb[legacy_name])
                removed_sheets.append(legacy_name)

        # もし全てのシートが消えた場合はデフォルト「テーマ1」を作成
        if not wb.sheetnames:
            wb.create_sheet(title="テーマ1")

        # 残ったすべてのシート（固定テーマ / AIポスト）をそれぞれ最適書式に統一
        processed_themes = []
        has_ai_sheet = False
        for s_name in list(wb.sheetnames):
            ws = wb[s_name]
            if _is_ai_sheet(ws, s_name):
                has_ai_sheet = True
                ai_settings, prompts = _read_ai_sheet_data(ws, legacy_settings)
                _apply_ai_sheet_design(ws, ai_settings, prompts)
                processed_themes.append(f"{s_name}[AI:{len(prompts)}件]")
            else:
                settings, tweets = _read_existing_sheet_data(ws, legacy_settings)
                _apply_theme_sheet_design(ws, settings, tweets)
                processed_themes.append(f"{s_name}({len(tweets)}件)")

        # AIポストシートがまだ無ければ、デフォルトシート（初期値: 無効）を自動追加
        if not has_ai_sheet:
            ai_title = "AIポスト"
            ws_ai = wb.create_sheet(title=ai_title)
            default_ai_st = {
                "time_range": "0:00-0:00",
                "weekdays": "毎日",
                "interval": "120~360分",
                "active": "無効",
                "memo": DEFAULT_AI_MEMO,
                "ai_engine": "duckai",
                "ai_model": "",
                "ai_fallback": "",
                "ai_window_link": "1",
                "ai_api_or_url": "",
            }
            sample_prompts = [
                {"no": 1, "text": "読者の共感を呼ぶ自然なXポストを1件作成してください。", "post_time": "", "image": "", "status": "有効", "posted_at": ""},
            ]
            _apply_ai_sheet_design(ws_ai, default_ai_st, sample_prompts)
            processed_themes.append(f"{ai_title}[AI:新規追加]")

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
