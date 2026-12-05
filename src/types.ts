export interface TweetItem {
  id: number;
  text: string;
  post_time?: string; // e.g. "7～10", "22～2", "7～10, 18～21", or ""
  image_path: string; // e.g. "images/photo1.jpg" or absolute path or folder
  status: 'pending' | 'posted' | 'failed' | 'skipped';
  posted_at?: string;
  error_message?: string;
  delete_time?: string; // e.g. "30分", "10秒", "1時間" (空欄時は自動削除設定に従う)
}

export const AI_ENGINES = [
  // ① ログイン・API不要グループ（常時候補 7種）
  'duckai',
  'gemini',
  'venice',
  'plai',
  'deepai',
  'copilot',
  'pollinations',
  // ② その他（APIキー設定済み / ローカル起動中 / 開いているタブのみ対象）
  'groq',
  'chatgpt',
  'grok',
  'claude',
  'perplexity',
  'deepseek',
  'qwen',
  'mistral',
  'openrouter',
  'ollama',
  'lmstudio',
  'chrome_builtin',
] as const;

export type AiEngine = (typeof AI_ENGINES)[number];

export interface AutoDeleteRule {
  kind: 'fixed' | 'ai';
  action: string;
  description: string;
  enabled: 0 | 1;
  minTime: number;
  maxTime: number;
  maxCount: number;
  unit: '分' | '秒' | '時間';
}

export interface AccountRuntimeSettings {
  showBrowser: 0 | 1;
  concurrentGuard: 0 | 1;
  stealthEnv: 0 | 1;
  startupWarmup: 0 | 1;
  idleWarmup: 0 | 1;
  aiSameRetryEnabled: 0 | 1;
  aiSameRetryCount: number;
  aiSkipWaitMin: number;
  aiSkipWaitMax: number;
  aiSkipDbEnabled: 0 | 1;
  aiNgCheckEnabled: 0 | 1;
}

export interface AiNgWordItem {
  word: string;
  enabled: 0 | 1;
  memo: string;
}

export interface ThemeSheet {
  id: string;
  name: string; // e.g. "テーマ1", "お知らせ", "AIポスト"
  activeTimeRange: string; // e.g. "0:00-0:00"
  weekdays: string; // e.g. "毎日", "平日", "月水金"
  intervalRange: string; // e.g. "120~360分"
  tweetOrderMode: number; // 0: 上から順, 1: ランダム
  isActive: boolean; // true: 有効, false: 無効
  memo?: string;
  tweets: TweetItem[];
  // AIポスト専用設定（固定ポストとは完全分離）
  isAiPost?: boolean;
  aiEngine?: string; // 単体またはカンマ区切り複数指定 (例: "duckai, gemini, venice")
  aiModel?: string; // 空欄=既定モデル自動 / カンマ区切り複数可
  aiFallback?: string; // 空欄=自動切替 / off=切替なし / カンマ区切り複数可
  aiWindowLink?: '1' | '0'; // 1=ON / 0=OFF
  aiApiOrUrl?: string; // APIキー / 接続URL (カンマ区切り複数可)
  aiHashtags?: string; // 半角#ハッシュタグ (,複数時は順番)
  aiSameRetryEnabled?: '1' | '0'; // 同一AIリトライ (1=ON / 0=OFF)
  aiNgWords?: string; // NG語句 (,・改行区切り / 出力時スキップ)
  aiSameRetryCount?: number; // 同一AIリトライ回数 (デフォルト3)
  aiSkipWaitRange?: string; // スキップ時待機時間 (例: "10~30分")
  aiSkipDbEnabled?: '1' | '0'; // スキップ時DB登録 (1=ON / 0=OFF)
  customProfileRows?: Array<{ label: string; value: string; desc?: string }>;
  // AIプロンプト構成項目（AIへは「# 番号. 項目名」形式で送信）
  aiRolePurpose?: string;
  aiPersona?: string;
  aiUsp?: string;
  aiTargetAudience?: string;
  aiKnowledge?: string;
  aiPostPurpose?: string;
  aiPostTheme?: string;
  aiPostAngle?: string;
  aiMainPrompt?: string;
  aiToneRules?: string;
  aiAccuracyRules?: string;
  aiPostGoal?: string; // 12. CTA・読者への行動設計
  aiExamples?: string;
  aiNgRules?: string;
  aiOutputRules?: string;
}

export interface AccountConfig {
  id: string;
  name: string;
  handle: string; // e.g. "@my_shop_account"
  postMethod?: 'browser' | 'api'; // 'browser' (Selenium / Playwright 完全無料) or 'api'
  // ブラウザ自動操縦用 (API完全不要)
  authToken?: string; // Colab / Cookie用 auth_token
  loginId?: string; // Xのログインメールアドレス or ユーザー名
  loginPassword?: string; // Xのパスワード
  authSecret2FA?: string; // 2段階認証TOTPキー（任意）
  profileDirName?: string; // Chromeプロファイル保存フォルダ（ログインセッション維持用）
  // API用（従来）
  apiKey: string;
  apiSecret: string;
  accessToken: string;
  accessSecret: string;
  bearerToken?: string;
  // Excel・間隔共通
  excelFileName: string;
  minIntervalSec: number; // e.g. 60
  maxIntervalSec: number; // e.g. 600
  intervalMinMinutes?: number; // e.g. 120
  intervalMaxMinutes?: number; // e.g. 360
  activeTimeStart?: string; // e.g. "0:00"
  activeTimeEnd?: string; // e.g. "0:00"
  tweetOrderMode?: number; // 0: 上から順, 1: ランダム
  repeatMode: boolean; // if true, reset pending after all posted
  isActive: boolean;
  tweets: TweetItem[];
  // テーマ別シート一覧（各シートが独立したテーマ＆設定を持つ）
  themes?: ThemeSheet[];
  // 自動ポスト削除設定（固定・AI別）
  autoDeleteSettings?: AutoDeleteRule[];
  // アカウント設定（検知対策＆AI生成・スキップ時動作）
  accountSettings?: AccountRuntimeSettings;
  // AI出力NG語句シート一覧
  aiNgWordsList?: AiNgWordItem[];
  // 提案1: 1窓・順番交代ローテーション個別設定（省略時は全体設定に準拠）
  actionsPerBatch?: number; // 1アカウントの1回の巡回で処理する件数 (例: 3)
  dmTargets?: DmTargetItem[];
}

export interface DmTargetItem {
  id: number;
  targetUsername: string; // 送信先 @ユーザー名
  messageText: string;    // 送信DM本文
  autoFollow: boolean;    // 送信前にフォローするか
  status: 'pending' | 'sent' | 'failed' | 'skipped';
  sent_at?: string;
  error_message?: string;
}

export interface BotOperationSettings {
  // 提案1: 1窓・順番交代ローテーション
  enableRotation: boolean; // 1窓交代ローテーションを行うか（Trueで常時1窓のみ）
  actionsPerRotation: number; // 1アカウントあたり何件ずつ実行して交代するか（例: 3〜5件）
  cycleCooldownMinutes: number; // 全アカウント1巡後の待機時間（分、例: 15〜30分）
  // 提案2: 画像・動画（リール等）の読み込みブロック
  blockMedia: boolean; // .jpg, .png, .mp4 等のメディア通信を遮断しメモリ50〜70%削減
  blockFonts: boolean; // Webフォント等の重いリソースも追加ブロック
}

export interface ExecutionLog {
  id: string;
  timestamp: string;
  accountId: string;
  accountHandle: string;
  level: 'info' | 'success' | 'warn' | 'error';
  message: string;
  tweetId?: number;
}
