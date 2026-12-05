import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
  AccountConfig,
  AccountRuntimeSettings,
  AiEngine,
  AiNgWordItem,
  AI_ENGINES,
  AutoDeleteRule,
  TweetItem,
  ThemeSheet,
  DmTargetItem,
} from '../types';

export const DEFAULT_THEME_MEMO =
  '投稿モード: 0=上から順 / 1=ランダム (数字だけでもOK) ｜ 下のシートを追加・複製するとテーマ別に管理できます';

export const DEFAULT_AI_MEMO =
  '例: フレンドリーで共感されやすい口調・絵文字1〜2個・ハッシュタグは1個まで（カンマ区切りでエンジン・モデル・API複数指定＆失敗時自動切替に対応）';

export const AI_ENGINE_LIST_GUIDE =
  '【①ログイン・API不要(7種): duckai ➔ gemini ➔ venice ➔ plai ➔ deepai ➔ copilot ➔ pollinations】\n' +
  '【②その他(API設定済・ローカル起動中・開いているタブのみ/13種): groq ➔ gemini ➔ chatgpt ➔ grok ➔ claude ➔ perplexity ➔ deepseek ➔ qwen ➔ mistral ➔ openrouter ➔ ollama ➔ lmstudio ➔ chrome_builtin】\n' +
  '※①の後に②へ移行 / geminiにAPIキー設定時はAPI実行しAPIエラー時はAI専用窓のWeb版へ自動フォールバック（リトライ・スキップ・NG語句は「アカウント設定」「AI出力NG語句」シートで設定）';

export const AUTO_DELETE_SHEET_NAME = '自動削除設定';
export const ACCOUNT_SETTINGS_SHEET_NAME = 'アカウント設定';
export const AI_NG_WORDS_SHEET_NAME = 'AI出力NG語句';
export const DEFAULT_AI_SKIP_WAIT_RANGE = '0';
export const DEFAULT_AI_RETRY_COUNT = 3;
export const DEFAULT_AI_SKIP_RULE_MEMO = 'ポリシー拒否・NG語句時は同一AI再試行後にスキップ';

export const DEFAULT_ACCOUNT_SETTINGS: AccountRuntimeSettings = {
  showBrowser: 1,
  concurrentGuard: 1,
  stealthEnv: 1,
  startupWarmup: 1,
  idleWarmup: 1,
  aiSameRetryEnabled: 1,
  aiSameRetryCount: 3,
  aiSkipWaitMin: 0,
  aiSkipWaitMax: 0,
  aiSkipDbEnabled: 0,
  aiNgCheckEnabled: 1,
};

export const DETECTION_COUNTERMEASURE_DEFS = [
  {
    key: 'showBrowser' as const,
    label: '画面表示(1=ON/0=OFF)',
    type: 'flag' as const,
    defaultValue: 1,
    description:
      'ブラウザ画面を表示して操作する設定です。1=ON: 通常のChrome画面を表示（人間らしい操作に見え、Bot検知・再ログイン要求対策に推奨） / 0=OFF: 画面を出さず裏で動作（軽量ですが検知リスクが上がります）',
  },
  {
    key: 'concurrentGuard' as const,
    label: '同時稼働ガード(1=ON/0=OFF)',
    type: 'flag' as const,
    defaultValue: 1,
    description:
      '同じアカウントの二重起動・他PCとの同時稼働を防ぐ機能です。1=ON: 同一PCでの重複起動や共有フォルダ経由の別PC同時ログインを自動ブロックし、強制ログアウトやロックを防止 / 0=OFF: 競合チェックを行わず起動',
  },
  {
    key: 'stealthEnv' as const,
    label: 'ステルス・環境整合(1=ON/0=OFF)',
    type: 'flag' as const,
    defaultValue: 1,
    description:
      'X側の自動化検知・環境不一致ログアウトを防ぐ保護機能です。1=ON: タイムゾーンを日本(Asia/Tokyo)に固定し、WebDriver痕跡隠し・WebRTCのIP漏れ防止・アカウントごとの自然な画面サイズ維持を実施 / 0=OFF: 標準ブラウザのまま動作',
  },
  {
    key: 'startupWarmup' as const,
    label: '起動時ウォームアップ(1=ON/0=OFF)',
    type: 'flag' as const,
    defaultValue: 1,
    description:
      'アプリ（ブラウザ）起動・アカウント切替直後にホームタイムラインを人間のように閲覧・スクロールする慣らし運転機能です（通常約5〜8秒 / 別PC移行ZIP直後は約10〜15秒）。1=ON: 起動直後に自動でタイムライン閲覧し、いきなりDM/リプを連発することによる検知・再ログイン要求を防止（推奨） / 0=OFF: 起動時の閲覧をスキップ',
  },
  {
    key: 'idleWarmup' as const,
    label: '待機中ウォームアップ(1=ON/0=OFF)',
    type: 'flag' as const,
    defaultValue: 1,
    description:
      'ターゲット間のランダム待機中（8秒以上の待機時）にホームタイムラインを自然に閲覧・スクロールする慣らし運転機能です。1=ON: 待機時間を増やさず本来の待機枠の中でタイムラインを閲覧し、人間らしい操作リズムを維持（推奨） / 0=OFF: 待機中は画面を動かさず待機のみ実施',
  },
];

export const AI_SKIP_SETTING_DEFS = [
  {
    key: 'aiSameRetryEnabled' as const,
    label: '生成不可時・同一AI再試行(1=ON/0=OFF)',
    type: 'flag' as const,
    defaultValue: 1,
    description:
      'AIが生成拒否・空欄・エラーを返した際、スキップする前に同じAIへ再送信するか設定します。1=ON: 下の「同一AI再試行回数」まで再試行して不可ならスキップ（推奨） / 0=OFF: 再試行せず1回で即スキップ',
  },
  {
    key: 'aiSameRetryCount' as const,
    label: '同一AI再試行回数(回)',
    type: 'int' as const,
    defaultValue: 3,
    description:
      '上の「同一AI再試行」が1=ONの時、同じAIへ最大何回まで文章を投げて生成できなければスキップするか指定します（初期値: 3回 / 3回連続で生成不可の場合のみスキップ）',
  },
  {
    key: 'aiSkipWaitMin' as const,
    label: 'スキップ時待機時間最小(分)',
    type: 'float' as const,
    defaultValue: 0,
    description:
      'ターゲットをスキップした後に次のターゲットへ進むまでの最短待機時間（分単位）です。0=待機なしで即次へ（例: 1〜3分なら「1」を入力 / 小数0.5分=30秒も指定可）',
  },
  {
    key: 'aiSkipWaitMax' as const,
    label: 'スキップ時待機時間最大(分)',
    type: 'float' as const,
    defaultValue: 0,
    description:
      'ターゲットをスキップした後に次のターゲットへ進むまでの最長待機時間（分単位）です。最小〜最大の間でランダム待機します（最小・最大とも0なら待機なしで即次へ）',
  },
  {
    key: 'aiSkipDbEnabled' as const,
    label: 'スキップ時DB登録(1=ON/0=OFF)',
    type: 'flag' as const,
    defaultValue: 0,
    description:
      'ターゲットをスキップした際、重複防止DBへ履歴登録するか指定します。0=OFF: DB登録しない（初期値・次回以降も対象として再試行可） / 1=ON: スキップ対象もDB登録して以後の巡回から除外',
  },
  {
    key: 'aiNgCheckEnabled' as const,
    label: 'AI出力NG語句チェック(1=ON/0=OFF)',
    type: 'flag' as const,
    defaultValue: 1,
    description:
      'AIが生成した文章に「AI出力NG語句」シートで有効(1=ON)になっている語句が含まれていた場合、送信せずスキップします（同一AI再試行ON時は指定回数再試行後にスキップ）。',
  },
];

export const DEFAULT_AI_NG_WORDS_LIST: AiNgWordItem[] = [
  { word: 'この投稿者に向けて', enabled: 1, memo: 'AI作成拒否の定型前置き' },
  { word: '作成することはできません', enabled: 1, memo: 'AI作成拒否文' },
  { word: 'できかねます', enabled: 1, memo: 'AI拒否表現' },
  { word: '成人確認を徹底し', enabled: 1, memo: 'AI倫理ガイドライン定型文' },
  { word: '法令順守について事実だけを明示', enabled: 1, memo: 'AI倫理ガイドライン定型文' },
  { word: 'お答えできません', enabled: 1, memo: 'AIリクエスト拒否' },
  { word: '控えさせていただきます', enabled: 1, memo: 'AI作成拒否表現' },
  { word: 'ポリシーに反する', enabled: 1, memo: 'AIポリシー違反警告' },
  { word: 'ガイドラインに違反', enabled: 1, memo: 'AIガイドライン警告' },
  { word: 'I cannot create', enabled: 1, memo: '英語AI作成拒否' },
  { word: "I'm sorry, but", enabled: 1, memo: '英語AI拒否前置き' },
];

export const DEFAULT_AUTO_DELETE_RULES: AutoDeleteRule[] = [
  {
    kind: 'fixed',
    action: '固定ポスト自動削除',
    description: '固定ポスト（基本・各テーマシート）投稿後の自動削除（※各行「削除時間」空欄時に適用）',
    enabled: 0,
    minTime: 30,
    maxTime: 60,
    maxCount: 0,
    unit: '分',
  },
  {
    kind: 'ai',
    action: 'AIポスト自動削除',
    description: 'AIポスト投稿後の自動削除（1=ONでAI生成投稿を自動削除）',
    enabled: 1,
    minTime: 1,
    maxTime: 10,
    maxCount: 0,
    unit: '秒',
  },
];

export const AI_PROMPT_PROFILE_DEFS = [
  {
    key: 'aiRolePurpose',
    label: '01. アカウントの役割・発信目的',
    bgHex: '#EDE9FE',
    argb: 'FFEDE9FE',
    defaultValue: '',
    description: 'アカウントの基本的な立ち位置・誰に何を届けるか・アカウント全体の運用目的を設定します（空欄で省略可）',
  },
  {
    key: 'aiPersona',
    label: '02. キャラクター設定',
    bgHex: '#E0E7FF',
    argb: 'FFE0E7FF',
    defaultValue: 'あなたはX(Twitter)で役立つ発信をする親しみやすく魅力的なユーザーです。',
    description: '年齢層・立場・発信ジャンル・性格など、発信者の人物像を設定します（空欄で省略可）',
  },
  {
    key: 'aiUsp',
    label: '03. 強み・アピールポイント（USP）',
    bgHex: '#CCFBF1',
    argb: 'FFCCFBF1',
    defaultValue: '',
    description: '他店・他アカウントにはない強み、実績、こだわり、選ばれる理由を記述します（空欄で省略可）',
  },
  {
    key: 'aiTargetAudience',
    label: '04. ターゲット層・読者心理',
    bgHex: '#E0F2FE',
    argb: 'FFE0F2FE',
    defaultValue: '日々の暮らしや仕事を少し良くしたいと思っている20〜40代のユーザー。小さな悩みや気づきに共感しやすい層。',
    description: '「誰に届けるか」と読者の属性・悩み・心理・興味関心をAIに伝えます（空欄で省略可）',
  },
  {
    key: 'aiKnowledge',
    label: '05. 発信する専門知識・前提情報',
    bgHex: '#F0FDF4',
    argb: 'FFF0FDF4',
    defaultValue: '',
    description: 'AIに踏まえておいてほしい業界知識・店舗情報・基礎知識や前提条件を記述します（空欄で省略可）',
  },
  {
    key: 'aiPostPurpose',
    label: '06. 投稿の目的・役割',
    bgHex: '#ECFCCB',
    argb: 'FFECFCCB',
    defaultValue: '',
    description: '1つ1つの投稿に持たせる役割（認知拡大・信頼構築・保存獲得・共感など）を指定します（空欄で省略可）',
  },
  {
    key: 'aiPostTheme',
    label: '07. 投稿テーマ・カテゴリー',
    bgHex: '#E0E7FF',
    argb: 'FFE0E7FF',
    defaultValue: '',
    description: 'A〜Hのテーマ一覧を貼り付けると「1クリック交互展開」の抽出元になります。AI実行時は順番に選ばれた1件のみが送信されます',
  },
  {
    key: 'aiPostAngle',
    label: '08. 投稿の切り口・視点',
    bgHex: '#F3E8FF',
    argb: 'FFF3E8FF',
    defaultValue: '',
    description: '投稿の切り口や視点を指定します。交互展開された行の切り口も自動でここに反映して送信されます（空欄で省略可）',
  },
  {
    key: 'aiMainPrompt',
    label: '09. 投稿作成ルール・構成',
    bgHex: '#EFF6FF',
    argb: 'FFEFF6FF',
    defaultValue: 'ターゲット層の悩みや関心に寄り添った、思わず共感や保存をしたくなる自然な日本語のXポストを作成してください。ハッシュタグや絵文字の多用は控えてください。',
    description: '内容の作り方・構成・文字数目安など具体的な作成指示を記述してください（改行を保持したままAIへ送信されます）',
  },
  {
    key: 'aiToneRules',
    label: '10. 口調・文体ルール',
    bgHex: '#FEF3C7',
    argb: 'FFFEF3C7',
    defaultValue: '一人称は使わず自然なです・ます調で、親しみやすく柔らかい文体にしてください。絵文字は文末に0〜1個まで、感嘆符（！）の連続は控えてください。',
    description: '一人称・敬語/タメ口・絵文字や記号の癖など、文章のトーンと口調を指定します（空欄で省略可）',
  },
  {
    key: 'aiAccuracyRules',
    label: '11. 情報の正確性・信頼性',
    bgHex: '#E0F2FE',
    argb: 'FFE0F2FE',
    defaultValue: '',
    description: '誇張禁止・断定を避ける・事実ベースで書くなど、正確性や信頼性に関するルールを記述します（空欄で省略可）',
  },
  {
    key: 'aiPostGoal',
    label: '12. CTA・読者への行動設計',
    bgHex: '#ECFCCB',
    argb: 'FFECFCCB',
    defaultValue: '読者の共感や納得を引き出し、いいね・保存・プロフィール閲覧・固定ポストの確認やリプライなど次の行動へ自然につなげること。',
    description: '投稿を読んだ後に読者に取ってほしい具体的な行動や誘導設計を指定します（空欄で省略可）',
  },
  {
    key: 'aiExamples',
    label: '13. お手本サンプル',
    bgHex: '#FCE7F3',
    argb: 'FFFCE7F3',
    defaultValue:
      '例1: 朝のたった5分で今日やることを3つだけ書き出すようにしたら、1日の焦りが驚くほど減りました。全部完璧にやろうとしない方が案外うまくいきますよね✨\n例2: 「あとでやろう」はだいたい忘れるので、2分で終わることはその場で片付けるようにしています。小さなストレスが溜まらなくておすすめです。',
    description: 'このアカウントらしい理想の投稿例を2〜3個記述してください。AIが口調・構成・距離感の参考にします（空欄で省略可）',
  },
  {
    key: 'aiNgRules',
    label: '14. NGルール',
    bgHex: '#FEE2E2',
    argb: 'FFFEE2E2',
    defaultValue: '・「素晴らしいですね！」「応援しています！」などの定型的なお世辞やAIっぽい表現は禁止\n・宣伝・営業・勧誘・過度なハッシュタグ（#）は禁止',
    description: '禁止ワード・AIっぽい定型句の禁止・避ける話題など、アカウント別のNGルールを記述してください（空欄で省略可）',
  },
  {
    key: 'aiOutputRules',
    label: '15. 出力ルール',
    bgHex: '#ECFDF5',
    argb: 'FFECFDF5',
    defaultValue: '※出力は投稿するメッセージ本文のみ（140文字以内）で返してください。挨拶や前置き（例：「了解しました」「投稿案:」）や引用符などの余計な注釈は一切含めないでください。',
    description: '本文のみ出力・前置きや「」禁止・文字数上限などの最終整形ルールです（最後に配置することでAIの遵守率を高めます・空欄で省略可）',
  },
] as const;

const TEMPLATE_MAX_ROW = 200;

function triggerBlobDownload(bytes: Uint8Array, fileName: string) {
  const safeFileName = fileName.endsWith('.xlsx') ? fileName : `${fileName}.xlsx`;
  const blob = new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = safeFileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export function createDefaultAiTheme(accountName = ''): ThemeSheet {
  return {
    id: `ai-theme-default-${Math.random().toString(36).slice(2, 7)}`,
    name: 'AIポスト',
    activeTimeRange: '0:00-0:00',
    weekdays: '毎日',
    intervalRange: '120~360分',
    tweetOrderMode: 1,
    isActive: false,
    memo: DEFAULT_AI_MEMO,
    isAiPost: true,
    aiEngine: 'duckai',
    aiModel: '',
    aiFallback: '',
    aiWindowLink: '1',
    aiApiOrUrl: '',
    aiHashtags: '',
    aiSameRetryEnabled: '1',
    aiNgWords: '',
    aiSameRetryCount: DEFAULT_AI_RETRY_COUNT,
    aiSkipWaitRange: DEFAULT_AI_SKIP_WAIT_RANGE,
    aiSkipDbEnabled: '1',
    aiRolePurpose: AI_PROMPT_PROFILE_DEFS[0].defaultValue,
    aiPersona: AI_PROMPT_PROFILE_DEFS[1].defaultValue,
    aiUsp: AI_PROMPT_PROFILE_DEFS[2].defaultValue,
    aiTargetAudience: AI_PROMPT_PROFILE_DEFS[3].defaultValue,
    aiKnowledge: AI_PROMPT_PROFILE_DEFS[4].defaultValue,
    aiPostPurpose: AI_PROMPT_PROFILE_DEFS[5].defaultValue,
    aiPostTheme: AI_PROMPT_PROFILE_DEFS[6].defaultValue,
    aiPostAngle: AI_PROMPT_PROFILE_DEFS[7].defaultValue,
    aiMainPrompt: AI_PROMPT_PROFILE_DEFS[8].defaultValue,
    aiToneRules: AI_PROMPT_PROFILE_DEFS[9].defaultValue,
    aiAccuracyRules: AI_PROMPT_PROFILE_DEFS[10].defaultValue,
    aiPostGoal: AI_PROMPT_PROFILE_DEFS[11].defaultValue,
    aiExamples: AI_PROMPT_PROFILE_DEFS[12].defaultValue,
    aiNgRules: AI_PROMPT_PROFILE_DEFS[13].defaultValue,
    aiOutputRules: AI_PROMPT_PROFILE_DEFS[14].defaultValue,
    tweets: [
      {
        id: 1,
        text: `${accountName ? `${accountName} 向け: ` : ''}日々の小さな気づきや共感できるテーマで自然なXポストを作成`,
        post_time: '',
        image_path: '',
        status: 'pending',
      },
    ],
  };
}

/**
 * AccountConfig からテーマ配列を正規化取得（レガシー互換）
 */
export function getAccountThemes(account: AccountConfig): ThemeSheet[] {
  if (account.themes && account.themes.length > 0) {
    return account.themes;
  }
  const minMin = account.intervalMinMinutes ?? Math.max(1, Math.round((account.minIntervalSec || 7200) / 60));
  const maxMin = account.intervalMaxMinutes ?? Math.max(minMin, Math.round((account.maxIntervalSec || 21600) / 60));
  const startTime = account.activeTimeStart || '0:00';
  const endTime = account.activeTimeEnd || '0:00';
  const mode = account.tweetOrderMode !== undefined ? account.tweetOrderMode : 1;

  return [
    {
      id: 'theme-1',
      name: 'テーマ1',
      activeTimeRange: `${startTime}-${endTime}`,
      weekdays: '毎日',
      intervalRange: `${minMin}~${maxMin}分`,
      tweetOrderMode: mode,
      isActive: account.isActive !== false,
      memo: DEFAULT_THEME_MEMO,
      tweets: account.tweets || [],
    },
    createDefaultAiTheme(account.name || account.handle),
  ];
}

/**
 * 1. アカウント情報.xlsx の生成（色付け＆罫線付き）
 */
export async function accountsInfoToExcelBinary(accounts: AccountConfig[]): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('アカウント情報');

  const headers = ['アカウントID', 'アカウントpw', 'アカウント名', 'auth_token'];
  const headerRow = ws.addRow(headers);
  headerRow.height = 26;
  headerRow.eachCell((cell) => {
    cell.font = { name: 'Yu Gothic UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF1E3A8A' } },
      left: { style: 'thin', color: { argb: 'FF3B82F6' } },
      bottom: { style: 'medium', color: { argb: 'FF1E3A8A' } },
      right: { style: 'thin', color: { argb: 'FF3B82F6' } },
    };
  });

  accounts.forEach((acc, idx) => {
    const r = ws.addRow([
      acc.loginId || acc.handle || '',
      acc.loginPassword || '',
      acc.name || '',
      acc.authToken || '',
    ]);
    r.height = 22;
    const bgArgb = idx % 2 === 1 ? 'FFF1F5F9' : 'FFFFFFFF';
    r.eachCell((cell) => {
      cell.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
      cell.alignment = { horizontal: 'left', vertical: 'middle' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      };
    });
  });

  ws.columns = [
    { width: 24 },
    { width: 24 },
    { width: 22 },
    { width: 36 },
  ];
  ws.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

export async function downloadAccountsInfoExcel(
  accounts: AccountConfig[],
  fileName = 'アカウント情報.xlsx'
): Promise<void> {
  const bytes = await accountsInfoToExcelBinary(accounts);
  triggerBlobDownload(bytes, fileName);
}

/**
 * アカウント情報.xlsx の読み込み
 */
export async function parseAccountsInfoExcel(
  file: File
): Promise<Array<{ id: string; loginId: string; loginPassword?: string; name?: string; authToken?: string }>> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const rows: any[] = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

        const parsed = rows
          .map((row, idx) => {
            const loginId = String(
              row['アカウントID'] || row['ID'] || row['ユーザー名'] || row['username'] || row['loginId'] || ''
            ).trim();
            const loginPassword = String(
              row['アカウントpw'] || row['pw'] || row['パスワード'] || row['password'] || ''
            ).trim();
            const name = String(row['アカウント名'] || row['名前'] || row['name'] || `アカウント #${idx + 1}`).trim();
            const authToken = String(row['auth_token'] || row['authToken'] || row['トークン'] || '').trim();

            return {
              id: `imported-${Date.now()}-${idx}`,
              loginId,
              loginPassword,
              name,
              authToken,
            };
          })
          .filter((item) => item.loginId || item.name);

        resolve(parsed);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsArrayBuffer(file);
  });
}

/**
 * 2A. AIポスト専用シートを紫系カラー＆削除耐性（200行書式＋条件付き書式）で書き込み
 */
function populateAiWorksheet(ws: ExcelJS.Worksheet, theme: ThemeSheet) {
  const borderThinSlate: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FFCBD5E1' } };
  const gridBorder: Partial<ExcelJS.Borders> = {
    top: borderThinSlate,
    left: borderThinSlate,
    bottom: borderThinSlate,
    right: borderThinSlate,
  };
  const hdrBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'medium', color: { argb: 'FF4C1D95' } },
    left: { style: 'thin', color: { argb: 'FF7C3AED' } },
    bottom: { style: 'thin', color: { argb: 'FFC4B5FD' } },
    right: { style: 'thin', color: { argb: 'FF7C3AED' } },
  };
  const valBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFC4B5FD' } },
    left: { style: 'thin', color: { argb: 'FFC4B5FD' } },
    bottom: { style: 'medium', color: { argb: 'FF4C1D95' } },
    right: { style: 'thin', color: { argb: 'FFC4B5FD' } },
  };

  // Row 1: 基本スケジュールヘッダー
  const r1 = ws.getRow(1);
  r1.height = 26;
  ['実行時間', '曜日', 'ポスト間隔', '投稿モード', '有効/無効', 'メモ'].forEach((h, i) => {
    const c = r1.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Yu Gothic UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4C1D95' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = hdrBorder;
  });

  // Row 2: 基本スケジュール値
  const aiModeStr = theme.tweetOrderMode === 0 ? '0: 上から順' : '1: ランダム';
  const r2 = ws.getRow(2);
  r2.height = 34;
  [
    theme.activeTimeRange || '0:00-0:00',
    theme.weekdays || '毎日',
    theme.intervalRange || '120~360分',
    aiModeStr,
    theme.isActive ? '有効' : '無効',
    theme.memo || DEFAULT_AI_MEMO,
  ].forEach((val, i) => {
    const c = r2.getCell(i + 1);
    c.value = val;
    c.border = valBorder;
    if (i < 4) {
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3E8FF' } };
      c.font = { name: 'Yu Gothic UI', size: 11, bold: true, color: { argb: 'FF4C1D95' } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    } else if (i === 4) {
      c.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: theme.isActive ? 'FFDCFCE7' : 'FFFEE2E2' },
      };
      c.font = {
        name: 'Yu Gothic UI',
        size: 10,
        bold: true,
        color: { argb: theme.isActive ? 'FF15803D' : 'FFB91C1C' },
      };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
    } else {
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      c.font = { name: 'Yu Gothic UI', size: 9, color: { argb: 'FF475569' } };
      c.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    }
  });

  // Row 3: AIエンジン設定ヘッダー
  const r3 = ws.getRow(3);
  r3.height = 28;
  [
    'AIエンジン',
    'AIモデル名(空欄=既定モデル自動)',
    'AIフォールバック候補(空欄=自動切替/off=切替なし)',
    'AI専用ウィンドウ連携(1=ON/0=OFF)',
    'AI APIキー / 接続URL',
    'ハッシュタグ(半角#出力 / ,複数時は順番)',
  ].forEach((h, i) => {
    const c = r3.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF312E81' } };
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    c.border = hdrBorder;
  });

  // Row 4: AIエンジン設定値
  const r4 = ws.getRow(4);
  r4.height = 30;
  [
    theme.aiEngine || 'duckai',
    theme.aiModel || '',
    theme.aiFallback || '',
    theme.aiWindowLink === '0' ? '0' : '1',
    theme.aiApiOrUrl || '',
    theme.aiHashtags || '',
  ].forEach((val, i) => {
    const c = r4.getCell(i + 1);
    c.value = val;
    c.border = valBorder;
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };
    c.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF312E81' } };
    c.alignment = { horizontal: i >= 4 ? 'left' : 'center', vertical: 'middle', wrapText: true };
  });

  // 入力支援ドロップダウン（カンマ複数入力を妨げないようエラー停止なし）
  ws.getCell('A4').dataValidation = {
    type: 'list',
    allowBlank: true,
    showErrorMessage: false,
    errorStyle: 'information',
    formulae: [`"${AI_ENGINES.join(',')}"`],
  };
  ws.getCell('D2').dataValidation = {
    type: 'list',
    allowBlank: true,
    showErrorMessage: false,
    errorStyle: 'information',
    formulae: ['"1: ランダム,0: 上から順"'],
  };
  ws.getCell('D4').dataValidation = {
    type: 'list',
    allowBlank: true,
    showErrorMessage: false,
    errorStyle: 'information',
    formulae: ['"1,0"'],
  };

  // Row 5: 利用可能AIエンジン19種(①➔②)＆カンマ複数指定ガイド
  ws.mergeCells('A5:F5');
  const r5Guide = ws.getRow(5);
  r5Guide.height = 54;
  const gCell = r5Guide.getCell(1);
  gCell.value = AI_ENGINE_LIST_GUIDE;
  gCell.font = { name: 'Yu Gothic UI', size: 9, bold: true, color: { argb: 'FF312E81' } };
  gCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDE9FE' } };
  gCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  for (let col = 1; col <= 6; col++) {
    r5Guide.getCell(col).border = {
      top: { style: 'thin', color: { argb: 'FFC4B5FD' } },
      left: { style: 'thin', color: { argb: 'FFC4B5FD' } },
      bottom: { style: 'thin', color: { argb: 'FFC4B5FD' } },
      right: { style: 'thin', color: { argb: 'FFC4B5FD' } },
    };
  }

  // Row 6: AIプロンプト構成テーブルヘッダー（AIに「# 番号. 項目名」形式で順に送信）
  const r6Hdr = ws.getRow(6);
  r6Hdr.height = 24;
  ws.mergeCells('B6:C6');
  ws.mergeCells('D6:F6');
  const pHdrPairs: Array<[number, string]> = [
    [1, 'プロンプト項目 (# 番号. 項目名送信)'],
    [2, 'AIへ送る設定内容（ここを編集）'],
    [4, '各項目の説明'],
  ];
  for (let col = 1; col <= 6; col++) {
    const cell = r6Hdr.getCell(col);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4338CA' } };
    cell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: col === 1 ? 'center' : 'left', vertical: 'middle' };
    cell.border = hdrBorder;
  }
  pHdrPairs.forEach(([col, title]) => {
    r6Hdr.getCell(col).value = title;
  });

  // Rows 7〜: カスタム項目名がある場合はそのまま保持し、通常時は15段構成テーブルを出力
  const customRows =
    Array.isArray(theme.customProfileRows) && theme.customProfileRows.length > 0
      ? theme.customProfileRows.filter((item) => String(item.label || '').trim())
      : null;

  const rowsToWrite: Array<{ label: string; value: string; desc: string; argb: string }> = customRows
    ? customRows.map((item, idx) => ({
        label: String(item.label || '').trim(),
        value: String(item.value ?? ''),
        desc: String(item.desc || ''),
        argb: AI_PROMPT_PROFILE_DEFS[idx % AI_PROMPT_PROFILE_DEFS.length].argb,
      }))
    : AI_PROMPT_PROFILE_DEFS.map((def) => {
        const rawVal = (theme as any)[def.key];
        return {
          label: def.label,
          value: rawVal !== undefined ? String(rawVal) : def.defaultValue,
          desc: def.description,
          argb: def.argb,
        };
      });

  rowsToWrite.forEach((rInfo, idx) => {
    const rowNum = 7 + idx;
    const row = ws.getRow(rowNum);
    ws.mergeCells(`B${rowNum}:C${rowNum}`);
    ws.mergeCells(`D${rowNum}:F${rowNum}`);

    const valStr = rInfo.value;

    for (let col = 1; col <= 6; col++) {
      const cell = row.getCell(col);
      cell.border = gridBorder;
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: col === 1 ? rInfo.argb : 'FFFFFFFF' },
      };
    }

    const labelCell = row.getCell(1);
    labelCell.value = rInfo.label;
    labelCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    labelCell.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };

    const valCell = row.getCell(2);
    valCell.value = valStr;
    valCell.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF0F172A' } };
    valCell.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };

    const descCell = row.getCell(4);
    descCell.value = rInfo.desc;
    descCell.font = { name: 'Yu Gothic UI', size: 9, color: { argb: 'FF475569' } };
    descCell.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };

    const lineEst = Math.max(
      valStr.split('\n').length,
      Math.ceil(valStr.length / 46),
      Math.ceil(rInfo.desc.length / 44),
      2
    );
    row.height = Math.min(115, Math.max(38, lineEst * 16 + 10));
  });

  const spacerRow = 7 + rowsToWrite.length;
  const tblHdrRow = spacerRow + 1;
  const dataStartRow = tblHdrRow + 1;

  ws.getRow(spacerRow).height = 10;

  // 個別テーマ・スケジュール一覧ヘッダー
  const rTblHdr = ws.getRow(tblHdrRow);
  rTblHdr.height = 26;
  ['No', 'AIプロンプト / 個別テーマ指示（空欄時は上の作成ルールを使用）', '投稿時間', '画像パス', '有効/無効', '最終生成日時'].forEach((h, i) => {
    const c = rTblHdr.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: i === 2 ? 'FFB45309' : 'FF5B21B6' } };
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    c.border = {
      top: { style: 'medium', color: { argb: 'FF4C1D95' } },
      left: { style: 'thin', color: { argb: 'FF475569' } },
      bottom: { style: 'medium', color: { argb: 'FF4C1D95' } },
      right: { style: 'thin', color: { argb: 'FF475569' } },
    };
  });

  const prompts = theme.tweets || [];
  const lastRow = Math.max(TEMPLATE_MAX_ROW + 15, prompts.length + 45);
  for (let idx = 0; idx <= lastRow - dataStartRow; idx++) {
    const rNum = dataStartRow + idx;
    const isEven = rNum % 2 === 0;
    const baseBg = isEven ? 'FFF5F3FF' : 'FFFFFFFF';
    const timeEmptyBg = isEven ? 'FFFEF9E7' : 'FFFFFDF5';
    const p = idx < prompts.length ? prompts[idx] : null;
    const row = ws.getRow(rNum);

    const noCell = row.getCell(1);
    noCell.value = p ? p.id || idx + 1 : null;
    noCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF64748B' } };
    noCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
    noCell.alignment = { horizontal: 'center', vertical: 'middle' };
    noCell.border = gridBorder;

    const textCell = row.getCell(2);
    textCell.value = p ? p.text || '' : null;
    textCell.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF0F172A' } };
    textCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
    textCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    textCell.border = gridBorder;

    const ptVal = p?.post_time?.trim() || '';
    const ptCell = row.getCell(3);
    ptCell.value = ptVal || null;
    ptCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF92400E' } };
    ptCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ptVal ? 'FFFEF3C7' : timeEmptyBg } };
    ptCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ptCell.border = gridBorder;

    const imgCell = row.getCell(4);
    imgCell.value = p && p.image_path ? p.image_path : null;
    imgCell.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF334155' } };
    imgCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
    imgCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    imgCell.border = gridBorder;

    const stLabel = p ? (p.status === 'skipped' || p.status === 'failed' ? '無効' : '有効') : null;
    const stCell = row.getCell(5);
    stCell.value = stLabel;
    stCell.alignment = { horizontal: 'center', vertical: 'middle' };
    stCell.border = gridBorder;
    if (stLabel === '無効') {
      stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
      stCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
    } else if (stLabel) {
      stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
      stCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF15803D' } };
    } else {
      stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
      stCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF15803D' } };
    }

    const dtCell = row.getCell(6);
    dtCell.value = p && p.posted_at ? p.posted_at : null;
    dtCell.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF475569' } };
    dtCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
    dtCell.alignment = { horizontal: 'center', vertical: 'middle' };
    dtCell.border = gridBorder;

    if (p && p.text && (p.text.includes('\n') || p.text.length > 48)) {
      const lines = Math.max(p.text.split('\n').length, Math.floor(p.text.length / 36) + 1);
      row.height = Math.min(140, Math.max(24, lines * 16 + 6));
    } else {
      row.height = 24;
    }
  }

  ws.columns = [
    { width: 28 },
    { width: 52 },
    { width: 28 },
    { width: 28 },
    { width: 34 },
    { width: 28 },
  ];
  ws.views = [{ state: 'frozen', ySplit: tblHdrRow, showGridLines: true }];

  ws.addConditionalFormatting({
    ref: 'E2',
    rules: [
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"無効"'],
        priority: 1,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEE2E2' } },
          font: { bold: true, color: { argb: 'FFB91C1C' } },
        },
      },
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"有効"'],
        priority: 2,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFDCFCE7' } },
          font: { bold: true, color: { argb: 'FF15803D' } },
        },
      },
    ],
  });

  ws.addConditionalFormatting({
    ref: `E${dataStartRow}:E${lastRow}`,
    rules: [
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"有効"'],
        priority: 1,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFDCFCE7' } },
          font: { bold: true, color: { argb: 'FF15803D' } },
        },
      },
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"無効"'],
        priority: 2,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEE2E2' } },
          font: { bold: true, color: { argb: 'FFB91C1C' } },
        },
      },
      {
        type: 'expression',
        formulae: [`AND(ISBLANK(E${dataStartRow}),MOD(ROW(),2)=0)`],
        priority: 3,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF5F3FF' } } },
      },
      {
        type: 'expression',
        formulae: [`AND(ISBLANK(E${dataStartRow}),MOD(ROW(),2)=1)`],
        priority: 4,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFFFFF' } } },
      },
    ],
  });

  ws.addConditionalFormatting({
    ref: `C${dataStartRow}:C${lastRow}`,
    rules: [
      {
        type: 'expression',
        formulae: [`LEN(TRIM(C${dataStartRow}))>0`],
        priority: 1,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF3C7' } },
          font: { bold: true, color: { argb: 'FF92400E' } },
        },
      },
      {
        type: 'expression',
        formulae: [`AND(LEN(TRIM(C${dataStartRow}))=0,MOD(ROW(),2)=0)`],
        priority: 2,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF9E7' } } },
      },
      {
        type: 'expression',
        formulae: [`AND(LEN(TRIM(C${dataStartRow}))=0,MOD(ROW(),2)=1)`],
        priority: 3,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFFDF5' } } },
      },
    ],
  });
}

/**
 * 2. テーマ別シートを色付き＆削除耐性（200行書式＋条件付き書式）で書き込み
 */
function populateThemeWorksheet(ws: ExcelJS.Worksheet, theme: ThemeSheet) {
  if (theme.isAiPost) {
    populateAiWorksheet(ws, theme);
    return;
  }
  const borderThinSlate: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FFCBD5E1' } };
  const gridBorder: Partial<ExcelJS.Borders> = {
    top: borderThinSlate,
    left: borderThinSlate,
    bottom: borderThinSlate,
    right: borderThinSlate,
  };

  // Row 1: テーマ設定ヘッダー (紺色)
  const settingsHeaders = ['実行時間', '曜日', 'ポスト間隔', '投稿モード', '有効/無効', 'メモ'];
  const r1 = ws.getRow(1);
  r1.height = 28;
  settingsHeaders.forEach((h, i) => {
    const c = r1.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Yu Gothic UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = {
      top: { style: 'medium', color: { argb: 'FF1E3A8A' } },
      left: { style: 'thin', color: { argb: 'FF3B82F6' } },
      bottom: { style: 'thin', color: { argb: 'FF93C5FD' } },
      right: { style: 'thin', color: { argb: 'FF3B82F6' } },
    };
  });

  // Row 2: テーマ設定値
  const modeStr = theme.tweetOrderMode === 0 ? '0: 上から順' : '1: ランダム';
  const activeStr = theme.isActive ? '有効' : '無効';
  const r2Vals = [
    theme.activeTimeRange || '0:00-0:00',
    theme.weekdays || '毎日',
    theme.intervalRange || '120~360分',
    modeStr,
    activeStr,
    theme.memo || DEFAULT_THEME_MEMO,
  ];
  const r2 = ws.getRow(2);
  r2.height = 42;
  r2Vals.forEach((val, i) => {
    const c = r2.getCell(i + 1);
    c.value = val;
    c.border = {
      top: { style: 'thin', color: { argb: 'FF93C5FD' } },
      left: { style: 'thin', color: { argb: 'FF93C5FD' } },
      bottom: { style: 'medium', color: { argb: 'FF1E3A8A' } },
      right: { style: 'thin', color: { argb: 'FF93C5FD' } },
    };
    if (i < 4) {
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F1FF' } };
      c.font = { name: 'Yu Gothic UI', size: 11, bold: true, color: { argb: 'FF1E3A8A' } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    } else if (i === 4) {
      c.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: theme.isActive ? 'FFDCFCE7' : 'FFFEE2E2' },
      };
      c.font = {
        name: 'Yu Gothic UI',
        size: 11,
        bold: true,
        color: { argb: theme.isActive ? 'FF15803D' : 'FFB91C1C' },
      };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
    } else {
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      c.font = { name: 'Yu Gothic UI', size: 9, color: { argb: 'FF475569' } };
      c.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    }
  });

  // Row 3: 空行スペーサー
  ws.getRow(3).height = 10;

  // Row 4: 投稿テーブルヘッダー
  const tweetHeaders = ['No', 'ツイート文章', '投稿時間', '画像パス', 'ステータス', '投稿日時', '削除時間'];
  const r4 = ws.getRow(4);
  r4.height = 26;
  tweetHeaders.forEach((h, i) => {
    const c = r4.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Yu Gothic UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: i === 2 || i === 6 ? 'FFB45309' : 'FF1E40AF' },
    };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = {
      top: { style: 'medium', color: { argb: 'FF1E3A8A' } },
      left: { style: 'thin', color: { argb: 'FF475569' } },
      bottom: { style: 'medium', color: { argb: 'FF1E3A8A' } },
      right: { style: 'thin', color: { argb: 'FF475569' } },
    };
  });

  // Row 5〜max(200, tweets.length+30): データ＆事前書式行
  const tweets = theme.tweets || [];
  const lastRow = Math.max(TEMPLATE_MAX_ROW, tweets.length + 30);

  for (let idx = 0; idx <= lastRow - 5; idx++) {
    const rNum = 5 + idx;
    const isEven = rNum % 2 === 0;
    const baseBg = isEven ? 'FFF1F5F9' : 'FFFFFFFF';
    const timeEmptyBg = isEven ? 'FFFEF9E7' : 'FFFFFDF5';

    const t = idx < tweets.length ? tweets[idx] : null;
    const row = ws.getRow(rNum);

    const noCell = row.getCell(1);
    noCell.value = t ? t.id || idx + 1 : null;
    noCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF64748B' } };
    noCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
    noCell.alignment = { horizontal: 'center', vertical: 'middle' };
    noCell.border = gridBorder;

    const textCell = row.getCell(2);
    textCell.value = t ? t.text || '' : null;
    textCell.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF0F172A' } };
    textCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
    textCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    textCell.border = gridBorder;

    const ptVal = t?.post_time?.trim() || '';
    const ptCell = row.getCell(3);
    ptCell.value = ptVal || null;
    ptCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF92400E' } };
    ptCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ptVal ? 'FFFEF3C7' : timeEmptyBg } };
    ptCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ptCell.border = gridBorder;

    const imgCell = row.getCell(4);
    imgCell.value = t && t.image_path ? t.image_path : null;
    imgCell.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF334155' } };
    imgCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
    imgCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    imgCell.border = gridBorder;

    const stVal = t ? t.status || 'pending' : null;
    const stCell = row.getCell(5);
    stCell.value = stVal;
    stCell.alignment = { horizontal: 'center', vertical: 'middle' };
    stCell.border = gridBorder;
    if (stVal === 'posted') {
      stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
      stCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF15803D' } };
    } else if (stVal === 'pending') {
      stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      stCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFB45309' } };
    } else if (stVal === 'failed') {
      stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
      stCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
    } else if (stVal === 'skipped') {
      stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
      stCell.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF475569' } };
    } else {
      stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
      stCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFB45309' } };
    }

    const dtCell = row.getCell(6);
    dtCell.value = t && t.posted_at ? t.posted_at : null;
    dtCell.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF475569' } };
    dtCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
    dtCell.alignment = { horizontal: 'center', vertical: 'middle' };
    dtCell.border = gridBorder;

    const delVal = t?.delete_time?.trim() || '';
    const delCell = row.getCell(7);
    delCell.value = delVal || null;
    delCell.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF92400E' } };
    delCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: delVal ? 'FFFEF3C7' : timeEmptyBg } };
    delCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    delCell.border = gridBorder;

    if (t && t.text && (t.text.includes('\n') || t.text.length > 48)) {
      const lines = Math.max(t.text.split('\n').length, Math.floor(t.text.length / 36) + 1);
      row.height = Math.min(140, Math.max(24, lines * 16 + 6));
    } else {
      row.height = 24;
    }
  }

  ws.columns = [
    { width: 14 }, // A: 実行時間 / No
    { width: 54 }, // B: 曜日 / ツイート文章
    { width: 18 }, // C: ポスト間隔 / 投稿時間
    { width: 26 }, // D: 投稿モード / 画像パス
    { width: 14 }, // E: 有効/無効 / ステータス
    { width: 34 }, // F: メモ / 投稿日時
    { width: 16 }, // G: 削除時間
  ];
  ws.views = [{ state: 'frozen', ySplit: 4, showGridLines: true }];

  // 条件付き書式（セルをDelete・ペーストしても色・ゼブラ保護）
  ws.addConditionalFormatting({
    ref: 'E2',
    rules: [
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"無効"'],
        priority: 1,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEE2E2' } },
          font: { bold: true, color: { argb: 'FFB91C1C' } },
        },
      },
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"有効"'],
        priority: 2,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFDCFCE7' } },
          font: { bold: true, color: { argb: 'FF15803D' } },
        },
      },
    ],
  });

  ws.addConditionalFormatting({
    ref: `E5:E${lastRow}`,
    rules: [
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"posted"'],
        priority: 1,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFDCFCE7' } },
          font: { bold: true, color: { argb: 'FF15803D' } },
        },
      },
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"投稿済"'],
        priority: 2,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFDCFCE7' } },
          font: { bold: true, color: { argb: 'FF15803D' } },
        },
      },
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"pending"'],
        priority: 3,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF3C7' } },
          font: { bold: true, color: { argb: 'FFB45309' } },
        },
      },
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"failed"'],
        priority: 4,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEE2E2' } },
          font: { bold: true, color: { argb: 'FFB91C1C' } },
        },
      },
      {
        type: 'cellIs',
        operator: 'equal',
        formulae: ['"skipped"'],
        priority: 5,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFE2E8F0' } },
          font: { color: { argb: 'FF475569' } },
        },
      },
      {
        type: 'expression',
        formulae: ['AND(ISBLANK(E5),MOD(ROW(),2)=0)'],
        priority: 6,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF1F5F9' } } },
      },
      {
        type: 'expression',
        formulae: ['AND(ISBLANK(E5),MOD(ROW(),2)=1)'],
        priority: 7,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFFFFF' } } },
      },
    ],
  });

  ws.addConditionalFormatting({
    ref: `C5:C${lastRow}`,
    rules: [
      {
        type: 'expression',
        formulae: ['LEN(TRIM(C5))>0'],
        priority: 1,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF3C7' } },
          font: { bold: true, color: { argb: 'FF92400E' } },
        },
      },
      {
        type: 'expression',
        formulae: ['AND(LEN(TRIM(C5))=0,MOD(ROW(),2)=0)'],
        priority: 2,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF9E7' } } },
      },
      {
        type: 'expression',
        formulae: ['AND(LEN(TRIM(C5))=0,MOD(ROW(),2)=1)'],
        priority: 3,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFFDF5' } } },
      },
    ],
  });

  for (const rng of [`A5:B${lastRow}`, `D5:D${lastRow}`, `F5:F${lastRow}`]) {
    ws.addConditionalFormatting({
      ref: rng,
      rules: [
        {
          type: 'expression',
          formulae: ['MOD(ROW(),2)=0'],
          priority: 1,
          style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF1F5F9' } } },
        },
        {
          type: 'expression',
          formulae: ['MOD(ROW(),2)=1'],
          priority: 2,
          style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFFFFF' } } },
        },
      ],
    });
  }

  ws.addConditionalFormatting({
    ref: `G5:G${lastRow}`,
    rules: [
      {
        type: 'expression',
        formulae: ['LEN(TRIM(G5))>0'],
        priority: 1,
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF3C7' } },
          font: { bold: true, color: { argb: 'FF92400E' } },
        },
      },
      {
        type: 'expression',
        formulae: ['AND(LEN(TRIM(G5))=0,MOD(ROW(),2)=0)'],
        priority: 2,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEF9E7' } } },
      },
      {
        type: 'expression',
        formulae: ['AND(LEN(TRIM(G5))=0,MOD(ROW(),2)=1)'],
        priority: 3,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFFDF5' } } },
      },
    ],
  });
}

function populateAutoDeleteWorksheet(ws: ExcelJS.Worksheet, rules?: AutoDeleteRule[]) {
  const rowsData = rules && rules.length > 0 ? rules : DEFAULT_AUTO_DELETE_RULES;
  const thinSlate: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FFCBD5E1' } };
  const medNavy: Partial<ExcelJS.Border> = { style: 'medium', color: { argb: 'FF1E293B' } };
  const hdrBorder: Partial<ExcelJS.Borders> = { top: medNavy, bottom: medNavy, left: thinSlate, right: thinSlate };
  const gridBorder: Partial<ExcelJS.Borders> = { top: thinSlate, bottom: thinSlate, left: thinSlate, right: thinSlate };

  const headers = [
    '自動削除アクション',
    '対象説明',
    '自動削除(1=ON/0=OFF)',
    '削除までの最小時間',
    '削除までの最大時間',
    '1回の最大削除件数(0=全件)',
    '時間単位(分/秒/時間)',
  ];
  const hdrFills = ['FF1E293B', 'FF1E293B', 'FF9F1239', 'FF0F766E', 'FF0F766E', 'FF0369A1', 'FFB45309'];
  const cellFills = ['FFF8FAFC', 'FFFFFFFF', 'FFFCE7F3', 'FFECFDF5', 'FFECFDF5', 'FFF0F9FF', 'FFFEF3C7'];
  const fontColors = ['FF0F172A', 'FF334155', 'FF9F1239', 'FF0F766E', 'FF0F766E', 'FF0369A1', 'FFB45309'];

  const r1 = ws.getRow(1);
  r1.height = 32;
  headers.forEach((h, i) => {
    const c = r1.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: hdrFills[i] } };
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    c.border = hdrBorder;
  });

  rowsData.forEach((item, idx) => {
    const row = ws.getRow(2 + idx);
    row.height = 38;
    const vals = [
      item.action,
      item.description,
      item.enabled ? 1 : 0,
      Math.max(0, Number(item.minTime ?? 0)),
      Math.max(0, Number(item.maxTime ?? 0)),
      Math.max(0, Number(item.maxCount ?? 0)),
      item.unit || '分',
    ];
    vals.forEach((val, i) => {
      const c = row.getCell(i + 1);
      c.value = val;
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: cellFills[i] } };
      c.font = { name: 'Yu Gothic UI', size: i === 1 ? 9 : 10, bold: i !== 1, color: { argb: fontColors[i] } };
      c.alignment = { horizontal: i === 1 ? 'left' : 'center', vertical: 'middle', wrapText: true };
      c.border = gridBorder;
    });
  });

  for (let r = 2; r <= 10; r++) {
    ws.getCell(`C${r}`).dataValidation = {
      type: 'list',
      allowBlank: true,
      showErrorMessage: false,
      errorStyle: 'information',
      formulae: ['"1,0"'],
    };
    ws.getCell(`G${r}`).dataValidation = {
      type: 'list',
      allowBlank: true,
      showErrorMessage: false,
      errorStyle: 'information',
      formulae: ['"分,秒,時間"'],
    };
  }

  ws.columns = [
    { width: 24 },
    { width: 52 },
    { width: 20 },
    { width: 18 },
    { width: 18 },
    { width: 22 },
    { width: 20 },
  ];
  ws.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
}

function populateAccountSettingsWorksheet(ws: ExcelJS.Worksheet, settings?: Partial<AccountRuntimeSettings>) {
  const cfg: AccountRuntimeSettings = { ...DEFAULT_ACCOUNT_SETTINGS, ...(settings || {}) };
  const thinSlate: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FFCBD5E1' } };
  const gridBorder: Partial<ExcelJS.Borders> = { top: thinSlate, bottom: thinSlate, left: thinSlate, right: thinSlate };

  const fmtFlag = (val: unknown, defVal: number) => {
    const num = Number(val ?? defVal) === 0 ? 0 : 1;
    return num === 1 ? '1=ON' : '0=OFF';
  };

  // Section 1: 検知・ログアウト対策設定
  ws.mergeCells('A1:C1');
  const s1Banner = ws.getRow(1);
  s1Banner.height = 24;
  s1Banner.getCell(1).value = '【検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）】';
  s1Banner.getCell(1).font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  s1Banner.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E1B4B' } };
  s1Banner.getCell(1).alignment = { horizontal: 'left', vertical: 'middle' };

  const s1Hdr = ws.getRow(2);
  s1Hdr.height = 24;
  [
    ['検知対策項目', 'FF1E293B', 'left'],
    ['設定値 (1=ON/0=OFF)', 'FF312E81', 'right'],
    ['機能の説明・動作仕様', 'FF1E293B', 'left'],
  ].forEach(([txt, bg, align], idx) => {
    const c = s1Hdr.getCell(idx + 1);
    c.value = txt;
    c.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
    c.alignment = { horizontal: align as 'left' | 'right', vertical: 'middle' };
    c.border = gridBorder;
  });

  DETECTION_COUNTERMEASURE_DEFS.forEach((d, idx) => {
    const rNum = 3 + idx;
    const row = ws.getRow(rNum);
    row.height = idx >= 3 ? 42 : 34;

    const c1 = row.getCell(1);
    c1.value = d.label;
    c1.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF0F172A' } };
    c1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDE9FE' } };
    c1.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    c1.border = gridBorder;

    const c2 = row.getCell(2);
    c2.value = fmtFlag(cfg[d.key], d.defaultValue);
    c2.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    c2.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: idx < 3 ? 'FFF8FAFC' : 'FFFEFCE8' } };
    c2.alignment = { horizontal: 'right', vertical: 'middle' };
    c2.border = gridBorder;

    const c3 = row.getCell(3);
    c3.value = d.description;
    c3.font = { name: 'Yu Gothic UI', size: 9, color: { argb: 'FF334155' } };
    c3.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
    c3.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    c3.border = gridBorder;

    ws.getCell(`B${rNum}`).dataValidation = {
      type: 'list',
      allowBlank: true,
      showErrorMessage: false,
      errorStyle: 'information',
      formulae: ['"1=ON,0=OFF"'],
    };
  });

  ws.getRow(8).height = 10;

  // Section 2: AI生成・スキップ時動作設定
  ws.mergeCells('A9:C9');
  const s2Banner = ws.getRow(9);
  s2Banner.height = 24;
  s2Banner.getCell(1).value = '【AI生成・スキップ時動作設定（再試行回数・スキップ時待機時間・DB登録）】';
  s2Banner.getCell(1).font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  s2Banner.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF7C2D12' } };
  s2Banner.getCell(1).alignment = { horizontal: 'left', vertical: 'middle' };

  const s2Hdr = ws.getRow(10);
  s2Hdr.height = 24;
  [
    ['スキップ・再試行項目', 'FF1E293B', 'left'],
    ['設定値', 'FF9A3412', 'right'],
    ['機能の説明・動作仕様', 'FF1E293B', 'left'],
  ].forEach(([txt, bg, align], idx) => {
    const c = s2Hdr.getCell(idx + 1);
    c.value = txt;
    c.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
    c.alignment = { horizontal: align as 'left' | 'right', vertical: 'middle' };
    c.border = gridBorder;
  });

  AI_SKIP_SETTING_DEFS.forEach((d, idx) => {
    const rNum = 11 + idx;
    const row = ws.getRow(rNum);
    row.height = 36;

    const c1 = row.getCell(1);
    c1.value = d.label;
    c1.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF0F172A' } };
    c1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
    c1.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    c1.border = gridBorder;

    const c2 = row.getCell(2);
    if (d.type === 'flag') {
      c2.value = fmtFlag(cfg[d.key], d.defaultValue);
      ws.getCell(`B${rNum}`).dataValidation = {
        type: 'list',
        allowBlank: true,
        showErrorMessage: false,
        errorStyle: 'information',
        formulae: ['"1=ON,0=OFF"'],
      };
    } else if (d.type === 'int') {
      c2.value = Math.max(1, Math.min(10, Number(cfg[d.key] ?? d.defaultValue)));
    } else {
      const fVal = Math.max(0, Number(cfg[d.key] ?? d.defaultValue));
      c2.value = fVal;
    }
    c2.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    c2.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: d.key === 'aiNgCheckEnabled' ? 'FFFEE2E2' : 'FFFEFCE8' },
    };
    c2.alignment = { horizontal: 'right', vertical: 'middle' };
    c2.border = gridBorder;

    const c3 = row.getCell(3);
    c3.value = d.description;
    c3.font = { name: 'Yu Gothic UI', size: 9, color: { argb: 'FF334155' } };
    c3.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
    c3.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    c3.border = gridBorder;
  });

  ws.columns = [
    { width: 34 },
    { width: 22 },
    { width: 102 },
  ];
  ws.views = [{ state: 'frozen', ySplit: 2, showGridLines: true }];
}

function populateAiNgWordsWorksheet(ws: ExcelJS.Worksheet, items?: AiNgWordItem[]) {
  const rowsData = items && items.length > 0 ? items : DEFAULT_AI_NG_WORDS_LIST;
  const thinSlate: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FFCBD5E1' } };
  const medRed: Partial<ExcelJS.Border> = { style: 'medium', color: { argb: 'FF7F1D1D' } };
  const hdrBorder: Partial<ExcelJS.Borders> = { top: medRed, bottom: medRed, left: thinSlate, right: thinSlate };
  const gridBorder: Partial<ExcelJS.Borders> = { top: thinSlate, bottom: thinSlate, left: thinSlate, right: thinSlate };

  const r1 = ws.getRow(1);
  r1.height = 28;
  ['NG語句（AI出力に含まれたらスキップ）', '有効(1=ON/0=OFF)', 'メモ・備考'].forEach((h, i) => {
    const c = r1.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF991B1B' } };
    c.alignment = { horizontal: i === 1 ? 'center' : 'left', vertical: 'middle', wrapText: true };
    c.border = hdrBorder;
  });

  const totalRows = Math.max(50, rowsData.length + 20);
  for (let idx = 0; idx < totalRows; idx++) {
    const rNum = 2 + idx;
    const item = idx < rowsData.length ? rowsData[idx] : null;
    const row = ws.getRow(rNum);
    row.height = 24;

    const cWord = row.getCell(1);
    cWord.value = item ? item.word : null;
    cWord.font = { name: 'Yu Gothic UI', size: 10, color: { argb: 'FF0F172A' } };
    cWord.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: item ? 'FFFEF2F2' : 'FFFFF5F5' } };
    cWord.alignment = { horizontal: 'left', vertical: 'middle' };
    cWord.border = gridBorder;

    const cEn = row.getCell(2);
    cEn.value = item ? (item.enabled === 0 ? '0=OFF' : '1=ON') : null;
    cEn.font = { name: 'Yu Gothic UI', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cEn.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDF2F8' } };
    cEn.alignment = { horizontal: 'right', vertical: 'middle' };
    cEn.border = gridBorder;

    const cMemo = row.getCell(3);
    cMemo.value = item ? item.memo || null : null;
    cMemo.font = { name: 'Yu Gothic UI', size: 9, color: { argb: 'FF334155' } };
    cMemo.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
    cMemo.alignment = { horizontal: 'left', vertical: 'middle' };
    cMemo.border = gridBorder;

    ws.getCell(`B${rNum}`).dataValidation = {
      type: 'list',
      allowBlank: true,
      showErrorMessage: false,
      errorStyle: 'information',
      formulae: ['"1=ON,0=OFF"'],
    };
  }

  ws.columns = [
    { width: 44 },
    { width: 20 },
    { width: 44 },
  ];
  ws.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
}

/**
 * アカウント名.xlsx（全テーマシート＋自動削除設定＋アカウント設定＋AI出力NG語句シート入り・カラー＆削除耐性書式）のバイナリ出力
 */
export async function accountMultiTabToBinary(account: AccountConfig): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const themes = getAccountThemes(account);
  const usedNames = new Set<string>();

  themes.forEach((theme, idx) => {
    let rawName = (theme.name || `テーマ${idx + 1}`).replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || `テーマ${idx + 1}`;
    let sheetName = rawName;
    let suffix = 2;
    while (usedNames.has(sheetName)) {
      sheetName = `${rawName.slice(0, 27)}_${suffix++}`;
    }
    usedNames.add(sheetName);

    const ws = wb.addWorksheet(sheetName);
    populateThemeWorksheet(ws, theme);
  });

  if (!usedNames.has(AUTO_DELETE_SHEET_NAME)) {
    const adWs = wb.addWorksheet(AUTO_DELETE_SHEET_NAME);
    populateAutoDeleteWorksheet(adWs, account.autoDeleteSettings);
  }
  if (!usedNames.has(ACCOUNT_SETTINGS_SHEET_NAME)) {
    const accWs = wb.addWorksheet(ACCOUNT_SETTINGS_SHEET_NAME);
    populateAccountSettingsWorksheet(accWs, account.accountSettings);
  }
  if (!usedNames.has(AI_NG_WORDS_SHEET_NAME)) {
    const ngWs = wb.addWorksheet(AI_NG_WORDS_SHEET_NAME);
    populateAiNgWordsWorksheet(ngWs, account.aiNgWordsList);
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

/**
 * アカウント名.xlsx のダウンロード
 */
export async function downloadAccountMultiTabExcel(
  account: AccountConfig,
  customFileName?: string
): Promise<void> {
  const bytes = await accountMultiTabToBinary(account);
  const baseName = customFileName || account.excelFileName || `${account.name}.xlsx`;
  triggerBlobDownload(bytes, baseName);
}

export async function downloadAccountExcel(
  tweets: TweetItem[],
  fileName: string,
  account?: AccountConfig
): Promise<void> {
  if (account) {
    await downloadAccountMultiTabExcel({ ...account, tweets }, fileName);
  } else {
    const fallbackAcc: AccountConfig = {
      id: 'temp',
      name: fileName.replace('.xlsx', ''),
      handle: '',
      apiKey: '',
      apiSecret: '',
      accessToken: '',
      accessSecret: '',
      excelFileName: fileName,
      minIntervalSec: 7200,
      maxIntervalSec: 21600,
      intervalMinMinutes: 120,
      intervalMaxMinutes: 360,
      activeTimeStart: '0:00',
      activeTimeEnd: '0:00',
      tweetOrderMode: 1,
      repeatMode: true,
      isActive: true,
      tweets,
    };
    await downloadAccountMultiTabExcel(fallbackAcc, fileName);
  }
}

export async function tweetsToExcelBinary(tweets: TweetItem[]): Promise<Uint8Array> {
  const fallbackAcc: AccountConfig = {
    id: 'temp',
    name: 'tweets',
    handle: '',
    apiKey: '',
    apiSecret: '',
    accessToken: '',
    accessSecret: '',
    excelFileName: 'tweets.xlsx',
    minIntervalSec: 7200,
    maxIntervalSec: 21600,
    intervalMinMinutes: 120,
    intervalMaxMinutes: 360,
    activeTimeStart: '0:00',
    activeTimeEnd: '0:00',
    tweetOrderMode: 1,
    repeatMode: true,
    isActive: true,
    tweets,
  };
  return accountMultiTabToBinary(fallbackAcc);
}

/**
 * Excel 読み込みパーサー
 * 新「テーマ別マルチシート形式（1〜2行目設定＋4行目ヘッダー＋投稿時間列）」と
 * 旧「設定＋ツイート文章形式」の両方を自動判別して読み込む
 */
export interface ParsedExcelResult {
  themes: ThemeSheet[];
  tweets: TweetItem[];
  autoDeleteSettings?: AutoDeleteRule[];
  accountSettings?: AccountRuntimeSettings;
  aiNgWordsList?: AiNgWordItem[];
  settings?: {
    intervalMinMinutes?: number;
    intervalMaxMinutes?: number;
    activeTimeStart?: string;
    activeTimeEnd?: string;
    tweetOrderMode?: number;
  };
}

function parseLegacyIntervalMinMax(intervalText: string): { minM: number; maxM: number } {
  const nums = (intervalText.normalize('NFKC').match(/\d+/g) || []).map((n) => parseInt(n, 10));
  if (nums.length >= 2) {
    const minM = Math.max(1, Math.min(nums[0], nums[1]));
    const maxM = Math.max(minM, Math.max(nums[0], nums[1]));
    return { minM, maxM };
  }
  if (nums.length === 1) {
    const v = Math.max(1, nums[0]);
    return { minM: v, maxM: v };
  }
  return { minM: 120, maxM: 360 };
}

export async function parseExcelFile(file: File): Promise<ParsedExcelResult> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();

    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });

        // 旧「設定」シートがあれば互換救出
        let legacySettings: ParsedExcelResult['settings'] = undefined;
        const configSheetName = workbook.SheetNames.find(
          (name) => name === '設定' || name === 'Config' || name === 'Setting'
        );
        if (configSheetName) {
          const configSheet = workbook.Sheets[configSheetName];
          const rawAoa: any[][] = XLSX.utils.sheet_to_json(configSheet, { header: 1, defval: '' });
          let intervalMin = 120;
          let intervalMax = 360;
          let startTime = '0:00';
          let endTime = '0:00';
          let mode = 1;

          for (let i = 0; i < rawAoa.length; i++) {
            const rowStr = rawAoa[i].join(' ');
            if (rowStr.includes('ツイート間隔') || rowStr.includes('範囲内')) {
              const valRow = rawAoa[i + 1] || rawAoa[i + 2] || [];
              const nums = valRow.filter((v: any) => typeof v === 'number' || (!isNaN(Number(v)) && v !== ''));
              if (nums.length >= 2) {
                intervalMin = Math.max(1, Number(nums[0]));
                intervalMax = Math.max(intervalMin, Number(nums[1]));
              }
            }
            if (rowStr.includes('ツイート実行時間') || rowStr.includes('時:分')) {
              const valRow = rawAoa[i + 1] || rawAoa[i + 2] || [];
              const times = valRow.filter((v: any) => String(v).includes(':'));
              if (times.length >= 2) {
                startTime = String(times[0]).trim();
                endTime = String(times[1]).trim();
              }
            }
            if (rowStr.includes('モード') || rowStr.includes('0:上から順')) {
              const valRow = rawAoa[i + 1] || rawAoa[i + 2] || [];
              const foundMode = valRow.find((v: any) => v === 0 || v === 1 || v === '0' || v === '1');
              if (foundMode !== undefined) mode = Number(foundMode);
            }
          }
          legacySettings = {
            intervalMinMinutes: intervalMin,
            intervalMaxMinutes: intervalMax,
            activeTimeStart: startTime,
            activeTimeEnd: endTime,
            tweetOrderMode: mode,
          };
        }

        const themes: ThemeSheet[] = [];
        let parsedAutoDeleteSettings: AutoDeleteRule[] | undefined = undefined;
        let parsedAccountSettings: AccountRuntimeSettings | undefined = undefined;
        let parsedAiNgWordsList: AiNgWordItem[] | undefined = undefined;

        for (let sIdx = 0; sIdx < workbook.SheetNames.length; sIdx++) {
          const sName = workbook.SheetNames[sIdx];
          if (sName === ACCOUNT_SETTINGS_SHEET_NAME) {
            const wsAcc = workbook.Sheets[sName];
            const aoaAcc: any[][] = XLSX.utils.sheet_to_json(wsAcc, { header: 1, defval: '' });
            const accCfg: AccountRuntimeSettings = { ...DEFAULT_ACCOUNT_SETTINGS };
            const parseOnOff = (raw: any, fallback: 0 | 1): 0 | 1 => {
              const s = String(raw ?? '').trim().normalize('NFKC').toLowerCase();
              if (!s) return fallback;
              if (s.startsWith('0') || ['off', 'false', '無効', 'no', 'しない'].includes(s)) return 0;
              if (s.startsWith('1') || ['on', 'true', '有効', 'yes', 'する'].includes(s)) return 1;
              return fallback;
            };
            const parseNum = (raw: any, fallback: number, minVal = 0): number => {
              const s = String(raw ?? '').trim().normalize('NFKC');
              const m = s.match(/(\d+(?:\.\d+)?)/);
              if (!m) return fallback;
              return Math.max(minVal, Number(m[1]));
            };
            for (const row of aoaAcc) {
              const label = String(row?.[0] || '').trim().normalize('NFKC');
              if (!label) continue;
              const val = row?.[1];
              if (label.includes('画面表示')) accCfg.showBrowser = parseOnOff(val, 1);
              else if (label.includes('同時稼働ガード')) accCfg.concurrentGuard = parseOnOff(val, 1);
              else if (label.includes('ステルス') || label.includes('環境整合')) accCfg.stealthEnv = parseOnOff(val, 1);
              else if (label.includes('起動時ウォームアップ')) accCfg.startupWarmup = parseOnOff(val, 1);
              else if (label.includes('待機中ウォームアップ')) accCfg.idleWarmup = parseOnOff(val, 1);
              else if (label.includes('同一AI再試行回数')) accCfg.aiSameRetryCount = Math.max(1, Math.min(10, Math.round(parseNum(val, 3, 1))));
              else if (label.includes('同一AI再試行') || label.includes('生成不可時')) accCfg.aiSameRetryEnabled = parseOnOff(val, 1);
              else if (label.includes('スキップ時待機時間最小')) accCfg.aiSkipWaitMin = parseNum(val, 0, 0);
              else if (label.includes('スキップ時待機時間最大')) accCfg.aiSkipWaitMax = parseNum(val, 0, 0);
              else if (label.includes('スキップ時DB登録')) accCfg.aiSkipDbEnabled = parseOnOff(val, 0);
              else if (label.includes('AI出力NG語句チェック') || label.includes('NG語句チェック')) accCfg.aiNgCheckEnabled = parseOnOff(val, 1);
            }
            if (accCfg.aiSkipWaitMax < accCfg.aiSkipWaitMin) accCfg.aiSkipWaitMax = accCfg.aiSkipWaitMin;
            parsedAccountSettings = accCfg;
            continue;
          }
          if (sName === AI_NG_WORDS_SHEET_NAME) {
            const wsNg = workbook.Sheets[sName];
            const aoaNg: any[][] = XLSX.utils.sheet_to_json(wsNg, { header: 1, defval: '' });
            const items: AiNgWordItem[] = [];
            for (let r = 1; r < aoaNg.length; r++) {
              const row = aoaNg[r] || [];
              const w = String(row[0] ?? '').trim();
              if (!w) continue;
              const rawEn = String(row[1] ?? '1').trim().normalize('NFKC').toLowerCase();
              const en: 0 | 1 = rawEn.startsWith('0') || ['off', 'false', '無効', 'no'].includes(rawEn) ? 0 : 1;
              const memo = String(row[2] ?? '').trim();
              items.push({ word: w, enabled: en, memo });
            }
            parsedAiNgWordsList = items;
            continue;
          }
          if (sName === AUTO_DELETE_SHEET_NAME) {
            const wsAd = workbook.Sheets[sName];
            const aoaAd: any[][] = XLSX.utils.sheet_to_json(wsAd, { header: 1, defval: '' });
            const clonedDefaults: AutoDeleteRule[] = DEFAULT_AUTO_DELETE_RULES.map((d) => ({ ...d }));
            const byKind = Object.fromEntries(clonedDefaults.map((d) => [d.kind, d])) as Record<'fixed' | 'ai', AutoDeleteRule>;
            for (let r = 1; r < Math.min(aoaAd.length, 20); r++) {
              const row = aoaAd[r] || [];
              const act = String(row[0] || '').trim().normalize('NFKC');
              if (!act) continue;
              const actLow = act.toLowerCase();
              const kind: 'fixed' | 'ai' | null =
                act.includes('固定') || actLow.startsWith('fixed')
                  ? 'fixed'
                  : actLow.includes('ai')
                  ? 'ai'
                  : null;
              if (!kind || !byKind[kind]) continue;
              const target = byKind[kind];
              const desc = String(row[1] || '').trim();
              if (desc) target.description = desc;
              const enRaw = String(row[2] ?? '').trim().normalize('NFKC').toLowerCase();
              target.enabled = ['1', 'on', 'true', '有効', 'はい', 'yes'].includes(enRaw) ? 1 : 0;
              const mn = Number(String(row[3] ?? '').trim().normalize('NFKC'));
              const mx = Number(String(row[4] ?? '').trim().normalize('NFKC'));
              const mc = Number(String(row[5] ?? '').trim().normalize('NFKC'));
              if (!isNaN(mn)) target.minTime = Math.max(0, Math.floor(mn));
              if (!isNaN(mx)) target.maxTime = Math.max(target.minTime, Math.floor(mx));
              if (!isNaN(mc)) target.maxCount = Math.max(0, Math.floor(mc));
              const unitRaw = String(row[6] || '').trim().normalize('NFKC').toLowerCase();
              if (['秒', 'sec', 'secs', 'second', 'seconds', 's'].includes(unitRaw)) target.unit = '秒';
              else if (['時間', '時', 'hour', 'hours', 'hr', 'hrs', 'h'].includes(unitRaw)) target.unit = '時間';
              else if (['分', 'min', 'mins', 'minute', 'minutes', 'm'].includes(unitRaw)) target.unit = '分';
            }
            parsedAutoDeleteSettings = clonedDefaults;
            continue;
          }
          if (sName === '設定' || sName === '日常ツイート') continue;

          const ws = workbook.Sheets[sName];
          const aoa: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
          if (aoa.length === 0) continue;

          const row0 = (aoa[0] || []).map((v) => String(v || '').trim().normalize('NFKC'));
          const engRowIdx = aoa.slice(0, 10).findIndex((rArr) => String(rArr?.[0] || '').trim().normalize('NFKC').includes('AIエンジン'));
          const skipRowIdx = aoa.slice(0, 12).findIndex((rArr) => String(rArr?.[0] || '').trim().normalize('NFKC').includes('同一AIリトライ'));
          const sNameLow = sName.trim().toLowerCase();
          const isAiPost =
            engRowIdx >= 0 || skipRowIdx >= 0 || sNameLow.startsWith('aiポスト') || sNameLow === 'ai';
          const hasThemeBanner = row0[0]?.includes('実行時間') && (row0[1]?.includes('曜日') || row0[2]?.includes('間隔'));

          let activeTimeRange = legacySettings
            ? `${legacySettings.activeTimeStart || '0:00'}-${legacySettings.activeTimeEnd || '0:00'}`
            : '0:00-0:00';
          let weekdays = '毎日';
          let intervalRange = legacySettings
            ? `${legacySettings.intervalMinMinutes || 120}~${legacySettings.intervalMaxMinutes || 360}分`
            : '120~360分';
          let tweetOrderMode = legacySettings?.tweetOrderMode ?? 1;
          let isActive = true;
          let memo = isAiPost ? DEFAULT_AI_MEMO : DEFAULT_THEME_MEMO;
          let aiEngine = 'duckai';
          let aiModel = '';
          let aiFallback = '';
          let aiWindowLink: '1' | '0' = '1';
          let aiApiOrUrl = '';
          let aiHashtags = '';
          let aiSameRetryEnabled: '1' | '0' = '1';
          let aiNgWords = '';
          let aiSameRetryCount = DEFAULT_AI_RETRY_COUNT;
          let aiSkipWaitRange = DEFAULT_AI_SKIP_WAIT_RANGE;
          let aiSkipDbEnabled: '1' | '0' = '1';

          if (hasThemeBanner && aoa.length > 1) {
            const row1 = aoa[1] || [];
            let timeCol = 0;
            let wkCol = 1;
            let ivCol = 2;
            let modeCol = -1;
            let activeCol = -1;
            let memoCol = -1;
            for (let c = 0; c < Math.min(row0.length, 12); c++) {
              const h = (row0[c] || '').toLowerCase();
              if (h.includes('実行時間')) timeCol = c;
              else if (h.includes('曜日')) wkCol = c;
              else if (h.includes('間隔')) ivCol = c;
              else if (h.includes('モード') && modeCol < 0) modeCol = c;
              else if ((h.includes('有効') || h.includes('状態') || h === 'status') && activeCol < 0) activeCol = c;
              else if (h.includes('メモ') && memoCol < 0) memoCol = c;
            }
            if (String(row1[timeCol] || '').trim()) activeTimeRange = String(row1[timeCol]).trim();
            if (String(row1[wkCol] || '').trim()) weekdays = String(row1[wkCol]).trim();
            if (String(row1[ivCol] || '').trim()) intervalRange = String(row1[ivCol]).trim();
            if (modeCol >= 0) {
              const rawMode = String(row1[modeCol] || '').trim().normalize('NFKC');
              if (rawMode) {
                tweetOrderMode = rawMode.startsWith('0') || (rawMode.includes('上') && !rawMode.includes('ランダム')) ? 0 : 1;
              }
            }
            if (activeCol >= 0) {
              const rawActive = String(row1[activeCol] || '').trim().normalize('NFKC').toLowerCase();
              if (rawActive) {
                isActive = !['無効', '停止', 'off', 'false', '0', 'disable', 'disabled', 'no', '×', '✕'].includes(rawActive);
              }
            }
            if (memoCol >= 0 && String(row1[memoCol] || '').trim()) {
              memo = String(row1[memoCol]).trim();
            }
          }

          let aiRolePurpose: string = AI_PROMPT_PROFILE_DEFS[0].defaultValue;
          let aiPersona: string = AI_PROMPT_PROFILE_DEFS[1].defaultValue;
          let aiUsp: string = AI_PROMPT_PROFILE_DEFS[2].defaultValue;
          let aiTargetAudience: string = AI_PROMPT_PROFILE_DEFS[3].defaultValue;
          let aiKnowledge: string = AI_PROMPT_PROFILE_DEFS[4].defaultValue;
          let aiPostPurpose: string = AI_PROMPT_PROFILE_DEFS[5].defaultValue;
          let aiPostTheme: string = AI_PROMPT_PROFILE_DEFS[6].defaultValue;
          let aiPostAngle: string = AI_PROMPT_PROFILE_DEFS[7].defaultValue;
          let aiMainPrompt: string = AI_PROMPT_PROFILE_DEFS[8].defaultValue;
          let aiToneRules: string = AI_PROMPT_PROFILE_DEFS[9].defaultValue;
          let aiAccuracyRules: string = AI_PROMPT_PROFILE_DEFS[10].defaultValue;
          let aiPostGoal: string = AI_PROMPT_PROFILE_DEFS[11].defaultValue;
          let aiExamples: string = AI_PROMPT_PROFILE_DEFS[12].defaultValue;
          let aiNgRules: string = AI_PROMPT_PROFILE_DEFS[13].defaultValue;
          let aiOutputRules: string = AI_PROMPT_PROFILE_DEFS[14].defaultValue;
          let customProfileRows: Array<{ label: string; value: string; desc?: string }> | undefined = undefined;

          // 投稿テーブルのヘッダー行を特定（列Aの項目名と誤認しないよう列B以降を判定）
          let headerRowIdx = isAiPost ? 24 : hasThemeBanner ? 3 : 0;
          for (let r = isAiPost ? 5 : hasThemeBanner ? 2 : 0; r < Math.min(aoa.length, 45); r++) {
            const rowVals = (aoa[r] || []).map((v) => String(v || '').trim().toLowerCase());
            const colsToCheck = rowVals.length > 1 ? rowVals.slice(1) : rowVals;
            if (
              colsToCheck.some(
                (v) =>
                  [
                    'ツイート文章',
                    'ポスト文章',
                    '本文',
                    'text',
                    'aiプロンプト / テーマ指示文',
                    'aiプロンプト / 個別テーマ指示(空欄時は上の【プロンプト】を使用)',
                    'aiプロンプト / 個別テーマ指示（空欄時は上の【プロンプト】を使用）',
                    'aiプロンプト',
                    'プロンプト',
                  ].includes(v) || v.startsWith('aiプロンプト')
              )
            ) {
              headerRowIdx = r;
              break;
            }
          }

          if (isAiPost && engRowIdx >= 0 && aoa.length > engRowIdx + 1) {
            const engVals = aoa[engRowIdx + 1] || [];
            const rawEng = String(engVals[0] || '').trim().toLowerCase();
            if (rawEng) {
              aiEngine = rawEng;
            }
            aiModel = String(engVals[1] || '').trim();
            aiFallback = String(engVals[2] || '').trim();
            const rawWin = String(engVals[3] || '1').trim().normalize('NFKC').toLowerCase();
            aiWindowLink = ['0', 'off', 'false', '無効', 'no'].includes(rawWin) ? '0' : '1';
            aiApiOrUrl = String(engVals[4] || '').trim();
            aiHashtags = String(engVals[5] || '').trim();

            if (skipRowIdx >= 0 && aoa.length > skipRowIdx + 1) {
              const skVals = aoa[skipRowIdx + 1] || [];
              const rawRe = String(skVals[0] ?? '1').trim().normalize('NFKC').toLowerCase();
              aiSameRetryEnabled = ['0', 'off', 'false', '無効', 'no'].includes(rawRe) ? '0' : '1';
              aiNgWords = String(skVals[1] || '').trim();
              const cntNum = Number(String(skVals[2] ?? '').trim().normalize('NFKC'));
              if (!isNaN(cntNum) && cntNum >= 1) {
                aiSameRetryCount = Math.max(1, Math.min(10, Math.floor(cntNum)));
              }
              const waitS = String(skVals[3] || '').trim();
              if (waitS) aiSkipWaitRange = waitS;
              const rawDb = String(skVals[4] ?? '1').trim().normalize('NFKC').toLowerCase();
              aiSkipDbEnabled = ['0', 'off', 'false', '無効', 'no'].includes(rawDb) ? '0' : '1';
            }

            const profileStart = Math.max(engRowIdx + 2, skipRowIdx >= 0 ? skipRowIdx + 2 : 0);
            const captured: Array<{ label: string; value: string; desc?: string }> = [];
            let seenProfileRows = false;
            const labelFieldMap: Record<string, (v: string) => void> = {
              'アカウントの役割・発信目的': (v) => { aiRolePurpose = v; },
              'キャラクター設定': (v) => { aiPersona = v; },
              'キャラ設定': (v) => { aiPersona = v; },
              '強み・アピールポイント(USP)': (v) => { aiUsp = v; },
              '自店の強み・アピールポイント(USP)': (v) => { aiUsp = v; },
              '自店の強み・アピールポイント': (v) => { aiUsp = v; },
              'ターゲット層・読者心理': (v) => { aiTargetAudience = v; },
              'ターゲット層': (v) => { aiTargetAudience = v; },
              '発信する専門知識・前提情報': (v) => { aiKnowledge = v; },
              '投稿の目的・役割': (v) => { aiPostPurpose = v; },
              '投稿の目的': (v) => { aiPostPurpose = v; },
              '投稿テーマ・カテゴリー': (v) => { aiPostTheme = v; },
              '投稿テーマ(切り口)': (v) => { aiPostTheme = v; },
              '投稿テーマ': (v) => { aiPostTheme = v; },
              '投稿の切り口・視点': (v) => { aiPostAngle = v; },
              '投稿作成ルール・構成': (v) => { aiMainPrompt = v; },
              'プロンプト': (v) => { aiMainPrompt = v; },
              '口調・文体ルール': (v) => { aiToneRules = v; },
              '情報の正確性・信頼性': (v) => { aiAccuracyRules = v; },
              'CTA・読者への行動設計': (v) => { aiPostGoal = v; },
              '具体的なCTA(行動喚起)': (v) => { aiPostGoal = v; },
              '具体的なCTA': (v) => { aiPostGoal = v; },
              'お手本サンプル': (v) => { aiExamples = v; },
              'NGルール': (v) => { aiNgRules = v; },
              '出力ルール': (v) => { aiOutputRules = v; },
            };

            for (let r = profileStart; r < Math.min(headerRowIdx, aoa.length); r++) {
              const rowArr = aoa[r] || [];
              const rawColA = String(rowArr[0] || '').trim();
              const lblRaw = rawColA.normalize('NFKC').replace(/^#\s*/, '').trim();
              if (!lblRaw) continue;
              if (lblRaw.includes('プロンプト項目') || lblRaw.includes('利用可能') || lblRaw.startsWith('【①') || lblRaw.startsWith('【ログイン') || lblRaw.startsWith('※')) {
                continue;
              }
              const lblNoNum = lblRaw.replace(/^\d+[.．]\s*/, '').trim();
              const val = String(rowArr[1] ?? '');
              const desc = String(rowArr[3] ?? '').trim();
              seenProfileRows = true;
              captured.push({ label: rawColA, value: val, desc });
              if (labelFieldMap[lblNoNum]) {
                labelFieldMap[lblNoNum](val);
              }
            }

            if (seenProfileRows) {
              const stdLabels = new Set(AI_PROMPT_PROFILE_DEFS.map((d) => d.label.normalize('NFKC').trim()));
              const capLabels = captured.map((c) => c.label.normalize('NFKC').replace(/^#\s*/, '').trim());
              if (
                captured.length !== AI_PROMPT_PROFILE_DEFS.length ||
                capLabels.some((lbl) => !stdLabels.has(lbl))
              ) {
                customProfileRows = captured;
              }
            }
          }

          const headers = (aoa[headerRowIdx] || []).map((v) => String(v || '').trim().toLowerCase());
          let noCol = headers.findIndex((h) => ['no', 'no.', 'id', '番号'].includes(h));
          let textCol = headers.findIndex(
            (h) =>
              [
                'ツイート文章',
                'ポスト文章',
                'ツイート本文',
                '本文',
                'text',
                'aiプロンプト / テーマ指示文',
                'aiプロンプト / 個別テーマ指示(空欄時は上の【プロンプト】を使用)',
                'aiプロンプト / 個別テーマ指示（空欄時は上の【プロンプト】を使用）',
                'aiプロンプト',
                'プロンプト',
              ].includes(h) || h.startsWith('aiプロンプト')
          );
          const ptCol = headers.findIndex((h) => ['投稿時間', '投稿時間帯', '時間指定', 'post_time', 'time'].includes(h));
          let imgCol = headers.findIndex((h) => ['画像パス', '画像', '画像フォルダ', 'image_path', 'image'].includes(h));
          let statusCol = headers.findIndex((h) => ['ステータス', 'status', '有効/無効'].includes(h));
          let dateCol = headers.findIndex((h) => ['投稿日時', 'posted_at', '最終生成日時'].includes(h));
          const delCol = headers.findIndex((h) => h.includes('削除時間') || h === 'delete_time' || h === 'auto_delete');

          if (textCol < 0) textCol = 1;
          if (noCol < 0) noCol = 0;
          if (imgCol < 0) imgCol = ptCol >= 0 ? 3 : 2;
          if (statusCol < 0) statusCol = ptCol >= 0 ? 4 : 3;
          if (dateCol < 0) dateCol = ptCol >= 0 ? 5 : 4;

          const parsedTweets: TweetItem[] = [];
          for (let r = headerRowIdx + 1; r < aoa.length; r++) {
            const row = aoa[r] || [];
            const text = String(row[textCol] ?? '').trim();
            const postTime = ptCol >= 0 ? String(row[ptCol] ?? '').trim() : '';
            const imagePath = String(row[imgCol] ?? '').trim();
            if (!text && !imagePath) continue;

            const rawStatus = String(row[statusCol] ?? '').trim().toLowerCase();
            let status: TweetItem['status'] = 'pending';
            if (isAiPost) {
              status = ['無効', '停止', 'off', 'false', '0', 'disabled', 'skipped', 'スキップ'].includes(rawStatus)
                ? 'skipped'
                : 'pending';
            } else {
              if (['posted', '投稿済', '投稿済み', '完了'].includes(rawStatus)) status = 'posted';
              else if (['failed', '失敗', 'エラー'].includes(rawStatus)) status = 'failed';
              else if (['skipped', 'スキップ'].includes(rawStatus)) status = 'skipped';
            }

            parsedTweets.push({
              id: Number(row[noCol]) || parsedTweets.length + 1,
              text,
              post_time: postTime,
              image_path: imagePath,
              status,
              posted_at: String(row[dateCol] ?? '').trim(),
              delete_time: delCol >= 0 ? String(row[delCol] ?? '').trim() : '',
            });
          }

          themes.push({
            id: `theme-${Date.now()}-${sIdx}`,
            name: sName,
            activeTimeRange,
            weekdays,
            intervalRange,
            tweetOrderMode,
            isActive,
            memo,
            tweets: parsedTweets,
            ...(isAiPost
              ? {
                  isAiPost: true,
                  aiEngine,
                  aiModel,
                  aiFallback,
                  aiWindowLink,
                  aiApiOrUrl,
                  aiHashtags,
                  aiSameRetryEnabled,
                  aiNgWords,
                  aiSameRetryCount,
                  aiSkipWaitRange,
                  aiSkipDbEnabled,
                  ...(customProfileRows ? { customProfileRows } : {}),
                  aiRolePurpose,
                  aiPersona,
                  aiUsp,
                  aiTargetAudience,
                  aiKnowledge,
                  aiPostPurpose,
                  aiPostTheme,
                  aiPostAngle,
                  aiMainPrompt,
                  aiToneRules,
                  aiAccuracyRules,
                  aiPostGoal,
                  aiExamples,
                  aiNgRules,
                  aiOutputRules,
                }
              : {}),
          });
        }

        // 旧AIポストシート内のスキップ/NG設定から、専用シート未搭載ファイル時の互換引き継ぎを実施
        const firstAiWithInline = themes.find((t) => t.isAiPost);
        if (!parsedAccountSettings && firstAiWithInline && (firstAiWithInline.aiSameRetryCount || firstAiWithInline.aiSkipWaitRange)) {
          const waitNums = (String(firstAiWithInline.aiSkipWaitRange || '0').normalize('NFKC').match(/\d+(?:\.\d+)?/g) || []).map(Number);
          const wMin = waitNums.length >= 1 ? Math.max(0, waitNums[0]) : 0;
          const wMax = waitNums.length >= 2 ? Math.max(wMin, waitNums[1]) : wMin;
          parsedAccountSettings = {
            ...DEFAULT_ACCOUNT_SETTINGS,
            aiSameRetryEnabled: firstAiWithInline.aiSameRetryEnabled === '0' ? 0 : 1,
            aiSameRetryCount: Math.max(1, Math.min(10, Number(firstAiWithInline.aiSameRetryCount || 3))),
            aiSkipWaitMin: wMin,
            aiSkipWaitMax: wMax,
            aiSkipDbEnabled: firstAiWithInline.aiSkipDbEnabled === '0' ? 0 : 1,
          };
        }
        if (!parsedAiNgWordsList && firstAiWithInline?.aiNgWords) {
          const extras = String(firstAiWithInline.aiNgWords)
            .split(/[,、\n;；]+/)
            .map((w) => w.trim())
            .filter(Boolean);
          if (extras.length > 0) {
            const seenW = new Set<string>();
            const mergedNg: AiNgWordItem[] = [];
            for (const item of [...DEFAULT_AI_NG_WORDS_LIST, ...extras.map((w) => ({ word: w, enabled: 1 as const, memo: '旧シートより移行' }))]) {
              const wl = item.word.toLowerCase();
              if (!seenW.has(wl)) {
                seenW.add(wl);
                mergedNg.push({ ...item });
              }
            }
            parsedAiNgWordsList = mergedNg;
          }
        }

        const primaryTheme = themes[0];
        const parsedInterval = primaryTheme ? parseLegacyIntervalMinMax(primaryTheme.intervalRange) : { minM: 120, maxM: 360 };
        const [startT, endT] = primaryTheme
          ? primaryTheme.activeTimeRange.split(/[-〜～]/).map((s) => s.trim())
          : ['0:00', '0:00'];

        resolve({
          themes,
          tweets: primaryTheme?.tweets || [],
          ...(parsedAutoDeleteSettings ? { autoDeleteSettings: parsedAutoDeleteSettings } : {}),
          ...(parsedAccountSettings ? { accountSettings: parsedAccountSettings } : {}),
          ...(parsedAiNgWordsList ? { aiNgWordsList: parsedAiNgWordsList } : {}),
          settings: legacySettings || {
            intervalMinMinutes: parsedInterval.minM,
            intervalMaxMinutes: parsedInterval.maxM,
            activeTimeStart: startT || '0:00',
            activeTimeEnd: endT || startT || '0:00',
            tweetOrderMode: primaryTheme?.tweetOrderMode ?? 1,
          },
        });
      } catch (err) {
        reject(err);
      }
    };

    reader.onerror = (error) => reject(error);
    reader.readAsArrayBuffer(file);
  });
}

/**
 * 7. dm_targets.xlsx 用のワークシート生成（自動DM＆フォロー用）
 */
export function dmTargetsToWorksheet(targets: DmTargetItem[]): XLSX.WorkSheet {
  const headers = ['id', 'target_username', 'message', 'status', 'auto_follow', 'sent_at', 'error_message'];
  const rows = targets.map((t) => [
    t.id,
    t.targetUsername.startsWith('@') ? t.targetUsername : `@${t.targetUsername}`,
    t.messageText,
    t.status,
    t.autoFollow ? 1 : 0,
    t.sent_at || '',
    t.error_message || '',
  ]);

  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [
    { wch: 8 },
    { wch: 22 },
    { wch: 45 },
    { wch: 12 },
    { wch: 12 },
    { wch: 20 },
    { wch: 25 },
  ];
  return ws;
}

export async function dmTargetsToExcelBinary(targets: DmTargetItem[]): Promise<Uint8Array> {
  const ws = dmTargetsToWorksheet(targets);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'DM送信先');
  const buffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Uint8Array(buffer);
}

export async function downloadDmTargetsExcel(
  targets: DmTargetItem[],
  fileName = 'dm_targets.xlsx'
): Promise<void> {
  const bytes = await dmTargetsToExcelBinary(targets);
  triggerBlobDownload(bytes, fileName);
}

export interface ParsedThemeCategory {
  title: string;
  items: string[];
}

function findThemeSectionBounds(lines: string[]): {
  secStart: number | null;
  secEnd: number;
  secHeading: string;
} {
  let secStart: number | null = null;
  let secEnd = lines.length;
  let secHeading = '## 5. 発信テーマ';
  let startNum: number | null = null;

  const startRe = /^(?:#{1,3}\s*)?(?:(\d+)[.．)]\s*)?(?:発信テーマ|投稿テーマ|テーマ一覧)(?:[\s（(].*)?$/;
  const endMdRe = /^#{1,2}\s+\d+[.．)]\s*/;
  const endNumRe = /^(\d+)[.．)]\s*\S/;

  for (let i = 0; i < lines.length; i++) {
    const st = lines[i].normalize('NFKC').trim();
    if (!st) continue;
    if (secStart === null) {
      const m = startRe.exec(st);
      if (m) {
        secStart = i;
        secHeading = lines[i].trim();
        startNum = m[1] ? parseInt(m[1], 10) : null;
        continue;
      }
    } else {
      if (endMdRe.test(st)) {
        secEnd = i;
        break;
      }
      if (startNum !== null) {
        const me = endNumRe.exec(st);
        if (me && parseInt(me[1], 10) === startNum + 1) {
          secEnd = i;
          break;
        }
      }
    }
  }
  return { secStart, secEnd, secHeading };
}

function cleanThemeCategoryTitle(title: string): string {
  const cleaned = String(title || '').trim().replace(/^[A-Za-zＡ-Ｚａ-ｚ][.．:：)]\s*/, '');
  return cleaned.trim() || String(title || '').trim();
}

export function parseInterleavedThemePrompts(rawText: string): {
  categories: ParsedThemeCategory[];
  prompts: string[];
} {
  const src = String(rawText || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  if (!src) return { categories: [], prompts: [] };

  const lines = src.split('\n');
  const { secStart, secEnd } = findThemeSectionBounds(lines);
  const targetLines = secStart !== null ? lines.slice(secStart + 1, secEnd) : lines;

  const categories: ParsedThemeCategory[] = [];
  let current: ParsedThemeCategory | null = null;
  let lastNumBullet = 0;

  const headingMdRe = /^#{2,4}\s*(.+)$/;
  const headingAlphaRe = /^([A-ZＡ-Ｚ][.．:：)]\s*.+)$/;
  const headingBracketRe = /^【([^】]+)】$/;
  const bulletRe = /^\s*(?:[-*・•▪▫◦]|(\d+)[.．)])\s*(.+)$/;
  const numSectionRe = /^(\d+)[.．)]\s*\S/;

  for (const ln of targetLines) {
    const stRaw = ln.trim();
    if (!stRaw) continue;
    const st = stRaw.normalize('NFKC');

    const mNumSec = numSectionRe.exec(st);
    if (mNumSec && current && categories.length >= 2) {
      const secNum = parseInt(mNumSec[1], 10);
      if (secNum >= 6 && secNum !== lastNumBullet + 1) {
        break;
      }
    }

    const mMd = headingMdRe.exec(st);
    const mAlpha = headingAlphaRe.exec(st);
    const mBrk = headingBracketRe.exec(st);
    const mBul = bulletRe.exec(ln.normalize('NFKC'));

    if (mMd) {
      current = { title: cleanThemeCategoryTitle(mMd[1].trim()), items: [] };
      categories.push(current);
      lastNumBullet = 0;
    } else if (mAlpha && !mBul) {
      current = { title: cleanThemeCategoryTitle(mAlpha[1].trim()), items: [] };
      categories.push(current);
      lastNumBullet = 0;
    } else if (mBrk && !mBul) {
      current = { title: cleanThemeCategoryTitle(mBrk[1].trim()), items: [] };
      categories.push(current);
      lastNumBullet = 0;
    } else if (mBul && current) {
      if (mBul[1]) {
        lastNumBullet = parseInt(mBul[1], 10) || lastNumBullet;
      }
      const itemTxt = mBul[2].trim();
      if (itemTxt) current.items.push(itemTxt);
    } else if (current && !st.startsWith('#')) {
      current.items.push(stRaw);
      lastNumBullet = 0;
    }
  }

  if (categories.length === 0) {
    const flat: string[] = [];
    for (const ln of targetLines) {
      const stRaw = ln.trim();
      if (!stRaw) continue;
      const mBul = bulletRe.exec(ln.normalize('NFKC'));
      const val = mBul ? mBul[2].trim() : stRaw;
      if (val) flat.push(`【今回の発信テーマ】\n${val}`);
    }
    return { categories: [], prompts: flat };
  }

  const maxLen = categories.reduce((mx, c) => Math.max(mx, c.items.length), 0);
  const prompts: string[] = [];
  if (maxLen === 0) {
    for (const c of categories) {
      prompts.push(`【今回の発信テーマ】\n${c.title}`);
    }
    return { categories, prompts };
  }

  for (let rIdx = 0; rIdx < maxLen; rIdx++) {
    for (const c of categories) {
      if (c.items.length === 0) {
        if (rIdx === 0) prompts.push(`【今回の発信テーマ】\n${c.title}`);
      } else if (rIdx < c.items.length) {
        prompts.push(`【今回の発信テーマ】${c.title}\n【今回の切り口・トピック】${c.items[rIdx]}`);
      }
    }
  }
  return { categories, prompts };
}

export function replaceThemeSectionInPrompt(rawPrompt: string): { text: string; changed: boolean } {
  const src = String(rawPrompt || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  if (!src.trim()) return { text: src, changed: false };
  const lines = src.split('\n');
  const { secStart, secEnd, secHeading } = findThemeSectionBounds(lines);
  if (secStart === null) return { text: src, changed: false };

  const replacement = [
    secHeading,
    '',
    '毎回あわせて指定される【今回の発信テーマ】および【今回の切り口・トピック】1つのみに沿って投稿を1件作成してください。',
    '',
  ];
  return {
    text: [...lines.slice(0, secStart), ...replacement, ...lines.slice(secEnd)].join('\n').trim(),
    changed: true,
  };
}
