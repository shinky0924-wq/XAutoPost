import React, { useState, useRef, useMemo } from 'react';
import {
  Plus,
  Copy,
  Trash2,
  Download,
  Upload,
  Image as ImageIcon,
  RotateCcw,
  Clock,
  ExternalLink,
  FileSpreadsheet,
  Play,
  Info,
  Edit2,
  Check,
  Sparkles,
  Bot,
  Shuffle,
  X,
  Sliders,
  ShieldAlert,
} from 'lucide-react';
import {
  AccountConfig,
  AccountRuntimeSettings,
  AI_ENGINES,
  AiNgWordItem,
  AutoDeleteRule,
  ThemeSheet,
  TweetItem,
} from '../types';
import {
  AI_PROMPT_PROFILE_DEFS,
  AI_SKIP_SETTING_DEFS,
  createDefaultAiTheme,
  DEFAULT_ACCOUNT_SETTINGS,
  DEFAULT_AI_MEMO,
  DEFAULT_AI_NG_WORDS_LIST,
  DEFAULT_AUTO_DELETE_RULES,
  DEFAULT_THEME_MEMO,
  DETECTION_COUNTERMEASURE_DEFS,
  downloadAccountMultiTabExcel,
  getAccountThemes,
  parseExcelFile,
  parseInterleavedThemePrompts,
  replaceThemeSectionInPrompt,
} from '../utils/excelHelper';
import { isTimeInRanges } from '../utils/timeFilter';

interface ExcelSheetEditorProps {
  account: AccountConfig;
  onUpdateAccount?: (updated: AccountConfig) => void;
  onUpdateTweets: (tweets: TweetItem[]) => void;
  onUpdateFileName: (fileName: string) => void;
  onNavigateToSimulator?: () => void;
}

export const ExcelSheetEditor: React.FC<ExcelSheetEditorProps> = ({
  account,
  onUpdateAccount,
  onUpdateTweets,
  onUpdateFileName,
  onNavigateToSimulator,
}) => {
  const themes = useMemo(() => getAccountThemes(account), [account]);
  const [activeThemeId, setActiveThemeId] = useState<string>(themes[0]?.id || 'theme-1');
  const [renamingThemeId, setRenamingThemeId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState<string>('');
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [dragOver, setDragOver] = useState(false);
  const [showThemeExpander, setShowThemeExpander] = useState(false);
  const [expanderSourceText, setExpanderSourceText] = useState('');
  const [expanderSetSequential, setExpanderSetSequential] = useState(true);
  const [expanderCleanPrompt, setExpanderCleanPrompt] = useState(true);
  const [expanderReplaceRows, setExpanderReplaceRows] = useState(true);
  const [showAutoDeleteModal, setShowAutoDeleteModal] = useState(false);
  const [showAccountSettingsModal, setShowAccountSettingsModal] = useState(false);
  const [showAiNgWordsModal, setShowAiNgWordsModal] = useState(false);
  const [newNgWordDraft, setNewNgWordDraft] = useState('');
  const [newNgMemoDraft, setNewNgMemoDraft] = useState('');

  const autoDeleteRules: AutoDeleteRule[] = useMemo(() => {
    const src = account.autoDeleteSettings;
    if (src && src.length > 0) return src;
    return DEFAULT_AUTO_DELETE_RULES.map((d) => ({ ...d }));
  }, [account.autoDeleteSettings]);

  const accountSettings: AccountRuntimeSettings = useMemo(
    () => ({ ...DEFAULT_ACCOUNT_SETTINGS, ...(account.accountSettings || {}) }),
    [account.accountSettings]
  );

  const aiNgWordsList: AiNgWordItem[] = useMemo(() => {
    const src = account.aiNgWordsList;
    if (src && src.length > 0) return src;
    return DEFAULT_AI_NG_WORDS_LIST.map((d) => ({ ...d }));
  }, [account.aiNgWordsList]);

  const handleUpdateAutoDeleteRule = (kind: 'fixed' | 'ai', patch: Partial<AutoDeleteRule>) => {
    if (!onUpdateAccount) return;
    const next = autoDeleteRules.map((r) => (r.kind === kind ? { ...r, ...patch } : r));
    onUpdateAccount({
      ...account,
      autoDeleteSettings: next,
    });
  };

  const handleUpdateAccountSettings = (patch: Partial<AccountRuntimeSettings>) => {
    if (!onUpdateAccount) return;
    const next: AccountRuntimeSettings = { ...accountSettings, ...patch };
    if (next.aiSkipWaitMax < next.aiSkipWaitMin) {
      next.aiSkipWaitMax = next.aiSkipWaitMin;
    }
    onUpdateAccount({
      ...account,
      accountSettings: next,
    });
  };

  const handleUpdateAiNgWordsList = (nextList: AiNgWordItem[]) => {
    if (!onUpdateAccount) return;
    onUpdateAccount({
      ...account,
      aiNgWordsList: nextList,
    });
  };

  const activeTheme = themes.find((t) => t.id === activeThemeId) || themes[0];

  const expanderPreview = useMemo(
    () => parseInterleavedThemePrompts(expanderSourceText),
    [expanderSourceText]
  );

  const detectedMainPromptThemes = useMemo(() => {
    const themeParsed = parseInterleavedThemePrompts(String(activeTheme?.aiPostTheme || ''));
    if (themeParsed.categories.length >= 2 && themeParsed.prompts.length >= 2) {
      return { ...themeParsed, sourceLabel: '投稿テーマ' as const };
    }
    const promptParsed = parseInterleavedThemePrompts(String(activeTheme?.aiMainPrompt || ''));
    return { ...promptParsed, sourceLabel: 'プロンプト' as const };
  }, [activeTheme?.aiPostTheme, activeTheme?.aiMainPrompt]);

  const handleOneClickExpandFromMainPrompt = () => {
    if (!activeTheme || detectedMainPromptThemes.prompts.length < 2) return;
    const added: TweetItem[] = detectedMainPromptThemes.prompts.map((txt, idx) => ({
      id: idx + 1,
      text: txt,
      post_time: '',
      image_path: '',
      status: 'pending',
      posted_at: '',
    }));
    const patch: Partial<ThemeSheet> = {
      tweets: added,
      tweetOrderMode: 0,
    };
    const cleaned = replaceThemeSectionInPrompt(String(activeTheme.aiMainPrompt || ''));
    if (cleaned.changed) {
      patch.aiMainPrompt = cleaned.text;
    }
    handleUpdateActiveTheme(patch);
  };

  const handleOpenThemeExpander = () => {
    const curTheme = String(activeTheme?.aiPostTheme || '');
    const curPrompt = String(activeTheme?.aiMainPrompt || '');
    if (curTheme && (curTheme.includes('\n') || curTheme.includes('###') || curTheme.includes('発信テーマ') || curTheme.includes('A.'))) {
      setExpanderSourceText(curTheme);
    } else if (curPrompt && (curPrompt.includes('###') || curPrompt.includes('発信テーマ'))) {
      setExpanderSourceText(curPrompt);
    } else {
      setExpanderSourceText('');
    }
    setShowThemeExpander(true);
  };

  const handleApplyExpandedThemes = () => {
    if (!activeTheme || expanderPreview.prompts.length === 0) return;
    const baseTweets: TweetItem[] = expanderReplaceRows ? [] : [...activeTheme.tweets];
    const startId = baseTweets.reduce((mx, t) => Math.max(mx, t.id), 0) + 1;
    const added: TweetItem[] = expanderPreview.prompts.map((txt, idx) => ({
      id: startId + idx,
      text: txt,
      post_time: '',
      image_path: '',
      status: 'pending',
      posted_at: '',
    }));

    const patch: Partial<ThemeSheet> = {
      tweets: [...baseTweets, ...added],
    };
    if (expanderSetSequential) {
      patch.tweetOrderMode = 0;
    }
    if (expanderCleanPrompt && activeTheme.aiMainPrompt) {
      const cleaned = replaceThemeSectionInPrompt(activeTheme.aiMainPrompt);
      if (cleaned.changed) {
        patch.aiMainPrompt = cleaned.text;
      }
    }
    handleUpdateActiveTheme(patch);
    setShowThemeExpander(false);
  };

  const handleResetAiTimestamps = () => {
    if (!activeTheme || !activeTheme.isAiPost) return;
    handleUpdateActiveTheme({
      tweets: activeTheme.tweets.map((t) => ({ ...t, posted_at: '' })),
    });
  };

  const calculateTwitterLength = (text: string): number => {
    let len = 0;
    for (let i = 0; i < text.length; i++) {
      const code = text.charCodeAt(i);
      if ((code >= 0x0020 && code <= 0x007e) || (code >= 0xff61 && code <= 0xff9f)) {
        len += 0.5;
      } else {
        len += 1;
      }
    }
    return Math.ceil(len);
  };

  const commitThemes = (nextThemes: ThemeSheet[]) => {
    if (onUpdateAccount) {
      onUpdateAccount({
        ...account,
        themes: nextThemes,
        tweets: nextThemes[0]?.tweets || account.tweets,
      });
    } else if (nextThemes[0]) {
      onUpdateTweets(nextThemes[0].tweets);
    }
  };

  const handleUpdateActiveTheme = (patch: Partial<ThemeSheet>) => {
    const nextThemes = themes.map((t) => (t.id === activeTheme.id ? { ...t, ...patch } : t));
    commitThemes(nextThemes);
  };

  const handleAddTheme = () => {
    const nextNum = themes.length + 1;
    const newTheme: ThemeSheet = {
      id: `theme-${Date.now()}`,
      name: `テーマ${nextNum}`,
      activeTimeRange: '0:00-0:00',
      weekdays: '毎日',
      intervalRange: '120~360分',
      tweetOrderMode: 1,
      isActive: true,
      memo: DEFAULT_THEME_MEMO,
      tweets: [
        {
          id: 1,
          text: '',
          post_time: '',
          image_path: '',
          status: 'pending',
        },
      ],
    };
    commitThemes([...themes, newTheme]);
    setActiveThemeId(newTheme.id);
  };

  const handleAddAiTheme = () => {
    const existingAiCount = themes.filter((t) => t.isAiPost).length;
    const sheetName = existingAiCount === 0 ? 'AIポスト' : `AIポスト${existingAiCount + 1}`;
    const baseAi = createDefaultAiTheme(account.name || account.handle);
    const newAiTheme: ThemeSheet = {
      ...baseAi,
      id: `ai-theme-${Date.now()}`,
      name: sheetName,
      isActive: true,
    };
    commitThemes([...themes, newAiTheme]);
    setActiveThemeId(newAiTheme.id);
  };

  const handleDuplicateTheme = () => {
    const clonedTweets = activeTheme.tweets.map((t, idx) => ({
      ...t,
      id: idx + 1,
      status: 'pending' as const,
      posted_at: '',
    }));
    const newTheme: ThemeSheet = {
      ...activeTheme,
      id: `theme-${Date.now()}`,
      name: `${activeTheme.name}_コピー`,
      tweets: clonedTweets,
    };
    commitThemes([...themes, newTheme]);
    setActiveThemeId(newTheme.id);
  };

  const handleDeleteTheme = (id: string) => {
    if (themes.length <= 1) {
      alert('最低1つのテーマシートが必要です。');
      return;
    }
    const remaining = themes.filter((t) => t.id !== id);
    commitThemes(remaining);
    if (activeTheme.id === id) {
      setActiveThemeId(remaining[0].id);
    }
  };

  const handleStartRename = (theme: ThemeSheet) => {
    setRenamingThemeId(theme.id);
    setRenameDraft(theme.name);
  };

  const handleFinishRename = () => {
    if (renamingThemeId && renameDraft.trim()) {
      const nextThemes = themes.map((t) =>
        t.id === renamingThemeId ? { ...t, name: renameDraft.trim() } : t
      );
      commitThemes(nextThemes);
    }
    setRenamingThemeId(null);
  };

  // 投稿行操作
  const handleAddRow = () => {
    const curTweets = activeTheme.tweets || [];
    const nextId = curTweets.length > 0 ? Math.max(...curTweets.map((t) => t.id)) + 1 : 1;
    const newTweet: TweetItem = {
      id: nextId,
      text: '',
      post_time: '',
      image_path: '',
      status: 'pending',
    };
    handleUpdateActiveTheme({ tweets: [...curTweets, newTweet] });
  };

  const handleDeleteRow = (id: number) => {
    handleUpdateActiveTheme({
      tweets: activeTheme.tweets.filter((t) => t.id !== id),
    });
  };

  const handleCellChange = (id: number, field: keyof TweetItem, value: any) => {
    handleUpdateActiveTheme({
      tweets: activeTheme.tweets.map((t) => (t.id === id ? { ...t, [field]: value } : t)),
    });
  };

  const handleResetAllToPending = () => {
    if (window.confirm(`テーマ「${activeTheme.name}」の全ステータスを未投稿 (pending) にリセットしますか？`)) {
      handleUpdateActiveTheme({
        tweets: activeTheme.tweets.map((t) => ({
          ...t,
          status: 'pending' as const,
          posted_at: '',
        })),
      });
    }
  };

  const handleDownloadExcel = () => {
    downloadAccountMultiTabExcel(account, account.excelFileName);
  };

  const applyImportedFile = async (file: File) => {
    const res = await parseExcelFile(file);
    if (res.themes.length === 0 && res.tweets.length === 0) {
      alert('有効なExcelデータが見つかりませんでした。');
      return;
    }
    if (onUpdateAccount && res.themes.length > 0) {
      onUpdateAccount({
        ...account,
        themes: res.themes,
        tweets: res.themes[0].tweets,
        autoDeleteSettings: res.autoDeleteSettings ?? account.autoDeleteSettings,
        accountSettings: res.accountSettings ?? account.accountSettings,
        aiNgWordsList: res.aiNgWordsList ?? account.aiNgWordsList,
        intervalMinMinutes: res.settings?.intervalMinMinutes ?? account.intervalMinMinutes,
        intervalMaxMinutes: res.settings?.intervalMaxMinutes ?? account.intervalMaxMinutes,
        activeTimeStart: res.settings?.activeTimeStart ?? account.activeTimeStart,
        activeTimeEnd: res.settings?.activeTimeEnd ?? account.activeTimeEnd,
        tweetOrderMode: res.settings?.tweetOrderMode ?? account.tweetOrderMode,
        excelFileName: file.name,
      });
      setActiveThemeId(res.themes[0].id);
    } else if (res.tweets.length > 0) {
      onUpdateTweets(res.tweets);
      onUpdateFileName(file.name);
    }
    const totalLoaded = res.themes.reduce((sum, th) => sum + th.tweets.length, 0);
    alert(`「${file.name}」から ${res.themes.length} テーマ（合計 ${totalLoaded} 件）を読み込みました！`);
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      await applyImportedFile(file);
    } catch (err: any) {
      alert(`Excelファイルの読み込みに失敗しました: ${err.message}`);
    }
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const handleDrop = async (e: React.DragEvent) => {
    e.preventDefault();
    setDragOver(false);
    const file = e.dataTransfer.files?.[0];
    if (file && (file.name.endsWith('.xlsx') || file.name.endsWith('.xls'))) {
      try {
        await applyImportedFile(file);
      } catch (err: any) {
        alert(`ファイル読み込みエラー: ${err.message}`);
      }
    }
  };

  const totalTweetsCount = themes.reduce((sum, th) => sum + th.tweets.length, 0);
  const now = new Date();

  return (
    <div className="space-y-4">
      {/* Top action header */}
      <div className="bg-neutral-900 border border-neutral-800 rounded-xl p-4 sm:p-5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div>
            <div className="flex items-center gap-2 flex-wrap">
              <FileSpreadsheet className="w-5 h-5 text-emerald-400" />
              <h3 className="text-base font-semibold text-white">
                テーマ別 Excel 管理（色付き・削除耐性書式対応）
              </h3>
              <span className="text-xs bg-sky-500/10 text-sky-400 border border-sky-500/20 px-2 py-0.5 rounded-full font-mono">
                {themes.length} テーマ / 計 {totalTweetsCount} 件
              </span>
            </div>
            <div className="flex items-center gap-2 mt-1.5">
              <span className="text-xs text-neutral-400">対象ファイル名:</span>
              <input
                id="input-excel-filename"
                type="text"
                value={account.excelFileName}
                onChange={(e) => onUpdateFileName(e.target.value)}
                className="text-xs font-mono bg-neutral-950 border border-neutral-800 rounded px-2 py-1 text-sky-400 w-48 focus:border-sky-500 focus:outline-none"
              />
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {onNavigateToSimulator && (
              <button
                id="btn-excel-test-now"
                type="button"
                onClick={onNavigateToSimulator}
                className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-sky-500 hover:bg-sky-400 text-neutral-950 text-xs font-bold transition cursor-pointer shadow-sm"
              >
                <Play className="w-3.5 h-3.5 fill-current" />
                テスト実行
              </button>
            )}

            <button
              id="btn-add-tweet-row"
              onClick={handleAddRow}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-white text-xs font-medium transition cursor-pointer ${
                activeTheme.isAiPost ? 'bg-violet-600 hover:bg-violet-500' : 'bg-emerald-600 hover:bg-emerald-500'
              }`}
            >
              <Plus className="w-4 h-4" />
              {activeTheme.isAiPost ? 'AIプロンプト追加' : 'ツイート追加'}
            </button>

            <button
              id="btn-download-excel"
              onClick={handleDownloadExcel}
              className="flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-emerald-700 hover:bg-emerald-600 text-white font-semibold text-xs transition cursor-pointer shadow-sm"
              title="色分け・200行事前書式・条件付き書式付きでExcel出力"
            >
              <Download className="w-4 h-4 text-emerald-200" />
              {account.excelFileName || `${account.name}.xlsx`} をDL
            </button>

            <label className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-neutral-800 hover:bg-neutral-700 text-neutral-200 border border-neutral-700 text-xs font-medium transition cursor-pointer">
              <Upload className="w-4 h-4 text-sky-400" />
              Excel取込
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx, .xls"
                className="hidden"
                onChange={handleFileUpload}
              />
            </label>

            <button
              type="button"
              onClick={() => setShowAutoDeleteModal(true)}
              className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-rose-900/40 hover:bg-rose-800/60 text-rose-200 border border-rose-500/40 text-xs font-semibold transition cursor-pointer"
              title="固定ポスト・AIポストの自動削除設定を編集"
            >
              <Trash2 className="w-3.5 h-3.5 text-rose-400" />
              自動ポスト削除設定
            </button>

            <button
              type="button"
              onClick={() => setShowAccountSettingsModal(true)}
              className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-amber-900/40 hover:bg-amber-800/60 text-amber-200 border border-amber-500/40 text-xs font-semibold transition cursor-pointer"
              title="別シート「アカウント設定」（検知対策・再試行回数・スキップ時待機時間・DB登録）を編集"
            >
              <Sliders className="w-3.5 h-3.5 text-amber-400" />
              再試行・スキップ設定
            </button>

            <button
              type="button"
              onClick={() => setShowAiNgWordsModal(true)}
              className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-red-950/60 hover:bg-red-900/70 text-red-200 border border-red-500/40 text-xs font-semibold transition cursor-pointer"
              title="別シート「AI出力NG語句」を編集"
            >
              <ShieldAlert className="w-3.5 h-3.5 text-red-400" />
              AI出力NG語句 ({aiNgWordsList.filter((w) => w.enabled === 1).length})
            </button>

            {!activeTheme.isAiPost && (
              <button
                id="btn-reset-pending"
                onClick={handleResetAllToPending}
                className="flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg bg-neutral-800/80 hover:bg-neutral-700 text-neutral-400 hover:text-neutral-200 text-xs transition cursor-pointer"
                title="このテーマの全ツイートを未投稿にリセット"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                リセット
              </button>
            )}
          </div>
        </div>

        <div
          onDragOver={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={() => setDragOver(false)}
          onDrop={handleDrop}
          className={`mt-3 p-2 rounded-lg border border-dashed text-center text-xs transition ${
            dragOver
              ? 'border-emerald-500 bg-emerald-500/10 text-emerald-300'
              : 'border-neutral-800 text-neutral-500 hover:border-neutral-700'
          }`}
        >
          既存の「{account.excelFileName}」をここにドラッグ＆ドロップすると、全テーマシート（固定ポスト・AIポスト）を自動読み込みします
        </div>
      </div>

      {/* Theme Sheet Tabs Bar (Excelの下シートを再現) */}
      <div className="flex items-center justify-between gap-2 flex-wrap bg-neutral-900 border border-neutral-800 rounded-xl p-2">
        <div className="flex items-center gap-1.5 overflow-x-auto pb-1 sm:pb-0">
          {themes.map((th) => {
            const isSelected = th.id === activeTheme.id;
            const isRenaming = renamingThemeId === th.id;

            return (
              <div
                key={th.id}
                onClick={() => !isRenaming && setActiveThemeId(th.id)}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-bold transition cursor-pointer border ${
                  isSelected
                    ? th.isAiPost
                      ? 'bg-[#4C1D95] text-white border-violet-400 shadow-sm'
                      : 'bg-[#1E3A8A] text-white border-blue-500 shadow-sm'
                    : th.isAiPost
                    ? 'bg-violet-950/30 text-violet-300 hover:text-white border-violet-800/60'
                    : 'bg-neutral-950 text-neutral-400 hover:text-neutral-200 border-neutral-800'
                }`}
              >
                <span
                  className={`w-2 h-2 rounded-full flex-shrink-0 ${
                    th.isActive ? 'bg-emerald-400' : 'bg-rose-400'
                  }`}
                  title={th.isActive ? '有効' : '無効'}
                />

                {isRenaming ? (
                  <div className="flex items-center gap-1" onClick={(e) => e.stopPropagation()}>
                    <input
                      type="text"
                      value={renameDraft}
                      onChange={(e) => setRenameDraft(e.target.value)}
                      onKeyDown={(e) => e.key === 'Enter' && handleFinishRename()}
                      autoFocus
                      className="w-24 bg-neutral-950 text-white px-1.5 py-0.5 rounded border border-sky-400 text-xs focus:outline-none"
                    />
                    <button
                      type="button"
                      onClick={handleFinishRename}
                      className="text-emerald-300 hover:text-white cursor-pointer"
                    >
                      <Check className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ) : (
                  <>
                    {th.isAiPost && <Bot className="w-3.5 h-3.5 text-violet-300 flex-shrink-0" />}
                    <span>{th.name}</span>
                    <span className="text-[10px] opacity-75 font-mono">({th.tweets.length})</span>
                    {isSelected && (
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          handleStartRename(th);
                        }}
                        className="ml-0.5 text-blue-200 hover:text-white cursor-pointer"
                        title="テーマ名を変更"
                      >
                        <Edit2 className="w-3 h-3" />
                      </button>
                    )}
                    {themes.length > 1 && (
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          handleDeleteTheme(th.id);
                        }}
                        className="ml-0.5 text-neutral-400 hover:text-rose-300 cursor-pointer"
                        title="このテーマを削除"
                      >
                        <Trash2 className="w-3 h-3" />
                      </button>
                    )}
                  </>
                )}
              </div>
            );
          })}
        </div>

        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={handleAddAiTheme}
            className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-violet-600/25 hover:bg-violet-600/40 text-violet-200 border border-violet-500/40 text-xs font-bold transition cursor-pointer"
          >
            <Sparkles className="w-3.5 h-3.5 text-violet-300" />
            AIポスト作成
          </button>
          <button
            type="button"
            onClick={handleAddTheme}
            className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-sky-500/15 hover:bg-sky-500/25 text-sky-300 border border-sky-500/30 text-xs font-semibold transition cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" />
            テーマ追加
          </button>
          <button
            type="button"
            onClick={handleDuplicateTheme}
            className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-neutral-800 hover:bg-neutral-700 text-neutral-300 border border-neutral-700 text-xs font-semibold transition cursor-pointer"
          >
            <Copy className="w-3.5 h-3.5" />
            複製
          </button>
        </div>
      </div>

      {/* Excel Rows 1-2 (Fixed) or Rows 1-4 (AI Post) Visual Banner */}
      {activeTheme.isAiPost ? (
        <div className="bg-neutral-900 border border-violet-500/40 rounded-xl overflow-hidden shadow-md space-y-0">
          <div className="px-3 py-2 bg-violet-950/60 border-b border-violet-800/50 flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="font-bold text-violet-200 flex items-center gap-1.5">
              <Bot className="w-4 h-4 text-violet-300" />
              AIポスト設定（固定ポストとは完全分離 ／ AI専用ウィンドウ: _AI_DEDICATED_WINDOW を使用）
            </span>
            <span className="text-[11px] text-violet-300/90 font-mono">
              ※ 各アカウントX窓とは別の固定ChromeウィンドウでAI連携を実行
            </span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs border-collapse min-w-[920px]">
              <thead>
                <tr className="bg-[#4C1D95] text-white font-bold text-center">
                  <th className="py-2 px-3 border border-violet-500/40 w-32">実行時間</th>
                  <th className="py-2 px-3 border border-violet-500/40 w-24">曜日</th>
                  <th className="py-2 px-3 border border-violet-500/40 w-28">ポスト間隔</th>
                  <th className="py-2 px-3 border border-violet-500/40 w-32">投稿モード</th>
                  <th className="py-2 px-3 border border-violet-500/40 w-24">有効/無効</th>
                  <th className="py-2 px-3 border border-violet-500/40">メモ（共通トーン・文字数・絵文字ルール等）</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td className="p-1.5 bg-[#F3E8FF] border border-violet-300 text-center">
                    <input
                      type="text"
                      value={activeTheme.activeTimeRange}
                      onChange={(e) => handleUpdateActiveTheme({ activeTimeRange: e.target.value })}
                      placeholder="0:00-0:00"
                      className="w-full bg-transparent text-center font-bold text-[#4C1D95] focus:bg-white focus:outline-none rounded py-1 px-1"
                    />
                  </td>
                  <td className="p-1.5 bg-[#F3E8FF] border border-violet-300 text-center">
                    <input
                      type="text"
                      value={activeTheme.weekdays}
                      onChange={(e) => handleUpdateActiveTheme({ weekdays: e.target.value })}
                      placeholder="毎日"
                      className="w-full bg-transparent text-center font-bold text-[#4C1D95] focus:bg-white focus:outline-none rounded py-1 px-1"
                    />
                  </td>
                  <td className="p-1.5 bg-[#F3E8FF] border border-violet-300 text-center">
                    <input
                      type="text"
                      value={activeTheme.intervalRange}
                      onChange={(e) => handleUpdateActiveTheme({ intervalRange: e.target.value })}
                      placeholder="120~360分"
                      className="w-full bg-transparent text-center font-bold text-[#4C1D95] focus:bg-white focus:outline-none rounded py-1 px-1"
                    />
                  </td>
                  <td className="p-1.5 bg-[#F3E8FF] border border-violet-300 text-center">
                    <select
                      value={activeTheme.tweetOrderMode}
                      onChange={(e) => handleUpdateActiveTheme({ tweetOrderMode: Number(e.target.value) })}
                      className="w-full bg-transparent text-center font-bold text-[#4C1D95] focus:bg-white focus:outline-none rounded py-1 cursor-pointer"
                    >
                      <option value={1}>1: ランダム</option>
                      <option value={0}>0: 上から順</option>
                    </select>
                  </td>
                  <td
                    className={`p-1.5 border border-violet-300 text-center ${
                      activeTheme.isActive ? 'bg-[#DCFCE7]' : 'bg-[#FEE2E2]'
                    }`}
                  >
                    <select
                      value={activeTheme.isActive ? '有効' : '無効'}
                      onChange={(e) => handleUpdateActiveTheme({ isActive: e.target.value === '有効' })}
                      className={`w-full bg-transparent text-center font-bold focus:outline-none rounded py-1 cursor-pointer ${
                        activeTheme.isActive ? 'text-[#15803D]' : 'text-[#B91C1C]'
                      }`}
                    >
                      <option value="有効">有効</option>
                      <option value="無効">無効</option>
                    </select>
                  </td>
                  <td className="p-2 bg-[#F8FAFC] border border-violet-300 text-[11px] text-slate-700">
                    <input
                      type="text"
                      value={activeTheme.memo || ''}
                      onChange={(e) => handleUpdateActiveTheme({ memo: e.target.value })}
                      placeholder={DEFAULT_AI_MEMO}
                      className="w-full bg-transparent text-slate-700 focus:bg-white focus:outline-none rounded px-1 py-0.5"
                    />
                  </td>
                </tr>
              </tbody>
            </table>
          </div>

          <div className="overflow-x-auto border-t border-violet-800/40">
            <table className="w-full text-xs border-collapse min-w-[1040px]">
              <thead>
                <tr className="bg-[#312E81] text-white font-bold text-center text-[11px]">
                  <th className="py-2 px-2 border border-indigo-500/40 w-48">AIエンジン (カンマ「,」で複数指定可)</th>
                  <th className="py-2 px-2 border border-indigo-500/40 w-44">AIモデル名(空欄=自動 / ,で複数可)</th>
                  <th className="py-2 px-2 border border-indigo-500/40 w-48">AIフォールバック候補(空欄=自動切替/off=切替なし)</th>
                  <th className="py-2 px-2 border border-indigo-500/40 w-40">AI専用ウィンドウ連携(1=ON/0=OFF)</th>
                  <th className="py-2 px-2 border border-indigo-500/40 w-56">AI APIキー / 接続URL (カンマ「,」で複数可)</th>
                  <th className="py-2 px-2 border border-indigo-500/40">ハッシュタグ(半角#出力 / ,複数時は順番)</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td className="p-1.5 bg-[#EEF2FF] border border-indigo-300 text-center">
                    <input
                      type="text"
                      value={activeTheme.aiEngine || 'duckai'}
                      onChange={(e) => handleUpdateActiveTheme({ aiEngine: e.target.value })}
                      placeholder="例: duckai, gemini, venice"
                      className="w-full bg-transparent text-center font-bold text-[#312E81] placeholder-indigo-400/70 focus:bg-white focus:outline-none rounded py-1 px-1 font-mono"
                    />
                  </td>
                  <td className="p-1.5 bg-[#EEF2FF] border border-indigo-300 text-center">
                    <input
                      type="text"
                      value={activeTheme.aiModel || ''}
                      onChange={(e) => handleUpdateActiveTheme({ aiModel: e.target.value })}
                      placeholder="空欄=自動 / 例: llama-3.3-70b, gemini-2.5-flash"
                      className="w-full bg-transparent text-center font-semibold text-[#312E81] placeholder-indigo-400/70 focus:bg-white focus:outline-none rounded py-1 px-1 font-mono"
                    />
                  </td>
                  <td className="p-1.5 bg-[#EEF2FF] border border-indigo-300 text-center">
                    <input
                      type="text"
                      value={activeTheme.aiFallback || ''}
                      onChange={(e) => handleUpdateActiveTheme({ aiFallback: e.target.value })}
                      placeholder="空欄=次のAIへ自動切替 / off=切替なし"
                      className="w-full bg-transparent text-center font-semibold text-[#312E81] placeholder-indigo-400/70 focus:bg-white focus:outline-none rounded py-1 px-1 font-mono"
                    />
                  </td>
                  <td className="p-1.5 bg-[#EEF2FF] border border-indigo-300 text-center">
                    <select
                      value={activeTheme.aiWindowLink === '0' ? '0' : '1'}
                      onChange={(e) => handleUpdateActiveTheme({ aiWindowLink: e.target.value as '1' | '0' })}
                      className="w-full bg-transparent text-center font-bold text-[#312E81] focus:bg-white focus:outline-none rounded py-1 cursor-pointer"
                    >
                      <option value="1">1 (ON: AI専用固定窓連携)</option>
                      <option value="0">0 (OFF: API/HTTPのみ)</option>
                    </select>
                  </td>
                  <td className="p-1.5 bg-[#EEF2FF] border border-indigo-300">
                    <input
                      type="text"
                      value={activeTheme.aiApiOrUrl || ''}
                      onChange={(e) => handleUpdateActiveTheme({ aiApiOrUrl: e.target.value })}
                      placeholder="例: gsk_xxx, AIza_yyy / gemini=AIza..., http://localhost:11434"
                      className="w-full bg-transparent text-left font-mono text-[#312E81] placeholder-indigo-400/70 focus:bg-white focus:outline-none rounded py-1 px-2"
                    />
                  </td>
                  <td className="p-1.5 bg-[#EEF2FF] border border-indigo-300">
                    <input
                      type="text"
                      value={activeTheme.aiHashtags || ''}
                      onChange={(e) => handleUpdateActiveTheme({ aiHashtags: e.target.value })}
                      placeholder="例: #朝活, #豆知識"
                      className="w-full bg-transparent text-left font-mono text-[#312E81] placeholder-indigo-400/70 focus:bg-white focus:outline-none rounded py-1 px-2"
                    />
                  </td>
                </tr>
              </tbody>
            </table>
          </div>

          {/* 再試行・スキップ・NG語句は専用シートへ分離（ショートカットバー） */}
          <div className="px-3 py-2 bg-amber-950/30 border-t border-amber-800/40 flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="text-amber-200/90 font-medium">
              ※ 同一AI再試行（{accountSettings.aiSameRetryEnabled ? `${accountSettings.aiSameRetryCount}回` : 'OFF'}）・スキップ時待機（{accountSettings.aiSkipWaitMin}〜{accountSettings.aiSkipWaitMax}分）・DB登録（{accountSettings.aiSkipDbEnabled ? 'ON' : 'OFF'}）・AI出力NG語句（{accountSettings.aiNgCheckEnabled ? `${aiNgWordsList.filter((w) => w.enabled === 1).length}件ON` : 'OFF'}）は専用シートで管理しています
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setShowAccountSettingsModal(true)}
                className="flex items-center gap-1 px-2.5 py-1 rounded bg-amber-700/80 hover:bg-amber-600 text-white font-bold text-[11px] cursor-pointer"
              >
                <Sliders className="w-3 h-3" />
                アカウント設定シートを編集
              </button>
              <button
                type="button"
                onClick={() => setShowAiNgWordsModal(true)}
                className="flex items-center gap-1 px-2.5 py-1 rounded bg-red-800/80 hover:bg-red-700 text-white font-bold text-[11px] cursor-pointer"
              >
                <ShieldAlert className="w-3 h-3" />
                AI出力NG語句シートを編集
              </button>
            </div>
          </div>

          <div className="px-3 py-2 bg-violet-950/40 border-t border-violet-800/40 flex flex-wrap items-center gap-1.5 text-[11px]">
            <span className="text-violet-200 font-bold mr-1">
              クリックで複数追加/解除 (①不要7種 ➔ ②その他13種 / 失敗時は次のAIへ自動切替):
            </span>
            {AI_ENGINES.map((eng) => {
              const selectedList = String(activeTheme.aiEngine || 'duckai')
                .split(/[,、;\n]+/)
                .map((s) => s.trim().toLowerCase())
                .filter(Boolean);
              const isSelected = selectedList.includes(eng);
              return (
                <button
                  key={eng}
                  type="button"
                  onClick={() => {
                    const nextList = isSelected
                      ? selectedList.filter((item) => item !== eng)
                      : [...selectedList, eng];
                    handleUpdateActiveTheme({
                      aiEngine: nextList.length > 0 ? nextList.join(', ') : eng,
                    });
                  }}
                  className={`px-2 py-0.5 rounded font-mono transition cursor-pointer border ${
                    isSelected
                      ? 'bg-violet-600 text-white border-violet-400 font-bold shadow-sm'
                      : 'bg-neutral-900/80 text-violet-300 border-violet-800/60 hover:bg-violet-900/50'
                  }`}
                >
                  {eng}
                </button>
              );
            })}
          </div>

          {/* 15段構成 AIプロンプト設定テーブル（AIへ # 番号. 項目名 形式で送信） */}
          <div className="border-t border-violet-700/60 bg-white text-slate-900">
            <div className="px-3 py-2 bg-[#4338CA] text-white flex flex-wrap items-center justify-between gap-2 text-[11px]">
              <span className="font-bold">
                📝 AIプロンプト構成（AIウィンドウへ # 番号. 項目名 形式で自動送信）
              </span>
              <div className="flex flex-wrap items-center gap-2">
                {detectedMainPromptThemes.categories.length >= 2 &&
                  detectedMainPromptThemes.prompts.length >= 2 && (
                    <button
                      type="button"
                      onClick={handleOneClickExpandFromMainPrompt}
                      className="flex items-center gap-1 px-2.5 py-1 rounded bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-bold text-[11px] transition cursor-pointer shadow-sm"
                    >
                      <Sparkles className="w-3.5 h-3.5" />
                      1クリックで【{detectedMainPromptThemes.sourceLabel}】から交互展開 ({detectedMainPromptThemes.categories.length}テーマ→
                      {detectedMainPromptThemes.prompts.length}件 / 0:上から順)
                    </button>
                  )}
                <button
                  type="button"
                  onClick={handleOpenThemeExpander}
                  className="flex items-center gap-1 px-2.5 py-1 rounded bg-teal-600 hover:bg-teal-500 text-white font-bold text-[11px] transition cursor-pointer shadow-sm"
                >
                  <Shuffle className="w-3.5 h-3.5" />
                  テーマ(A〜H)を交互行(40件等)に展開
                </button>
              </div>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-xs border-collapse min-w-[780px]">
                <tbody>
                  {activeTheme.customProfileRows && activeTheme.customProfileRows.length > 0
                    ? activeTheme.customProfileRows.map((rowItem, idx) => {
                        const bgHex = AI_PROMPT_PROFILE_DEFS[idx % AI_PROMPT_PROFILE_DEFS.length].bgHex;
                        return (
                          <tr key={`${rowItem.label}-${idx}`} className="border-b border-slate-200">
                            <td
                              className="w-56 p-2.5 font-bold text-slate-900 border-r border-slate-200 align-top whitespace-nowrap"
                              style={{ backgroundColor: bgHex }}
                            >
                              {rowItem.label}
                              <div className="text-[10px] font-mono text-slate-500 mt-0.5 font-normal">
                                # {rowItem.label}
                              </div>
                            </td>
                            <td className="p-2 bg-white border-r border-slate-200 align-top w-[48%]">
                              <textarea
                                rows={2}
                                value={rowItem.value}
                                onChange={(e) => {
                                  const nextCustom = (activeTheme.customProfileRows || []).map((c, cIdx) =>
                                    cIdx === idx ? { ...c, value: e.target.value } : c
                                  );
                                  handleUpdateActiveTheme({ customProfileRows: nextCustom });
                                }}
                                placeholder={`# ${rowItem.label} の内容を入力（空欄で省略可）`}
                                className="w-full bg-transparent text-xs text-slate-900 leading-relaxed focus:bg-indigo-50/40 focus:outline-none rounded p-1 resize-y"
                              />
                            </td>
                            <td className="p-2.5 bg-white text-[11px] text-slate-600 leading-relaxed align-top">
                              {rowItem.desc || ''}
                            </td>
                          </tr>
                        );
                      })
                    : AI_PROMPT_PROFILE_DEFS.map((def) => {
                        const currentVal =
                          (activeTheme as any)[def.key] !== undefined
                            ? String((activeTheme as any)[def.key])
                            : def.defaultValue;
                        return (
                          <tr key={def.key} className="border-b border-slate-200">
                            <td
                              className="w-56 p-2.5 font-bold text-slate-900 border-r border-slate-200 align-top whitespace-nowrap"
                              style={{ backgroundColor: def.bgHex }}
                            >
                              {def.label}
                              <div className="text-[10px] font-mono text-slate-500 mt-0.5 font-normal">
                                # {def.label}
                              </div>
                            </td>
                            <td className="p-2 bg-white border-r border-slate-200 align-top w-[48%]">
                              <textarea
                                rows={def.key === 'aiExamples' || def.key === 'aiNgRules' ? 3 : 2}
                                value={currentVal}
                                onChange={(e) =>
                                  handleUpdateActiveTheme({ [def.key]: e.target.value } as Partial<ThemeSheet>)
                                }
                                placeholder={`# ${def.label} の内容を入力（空欄で省略可）`}
                                className="w-full bg-transparent text-xs text-slate-900 leading-relaxed focus:bg-indigo-50/40 focus:outline-none rounded p-1 resize-y"
                              />
                            </td>
                            <td className="p-2.5 bg-white text-[11px] text-slate-600 leading-relaxed align-top">
                              {def.description}
                            </td>
                          </tr>
                        );
                      })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      ) : (
        <div className="bg-neutral-900 border border-neutral-800 rounded-xl overflow-hidden shadow-md">
          <div className="overflow-x-auto">
            <table className="w-full text-xs border-collapse min-w-[780px]">
              <thead>
                <tr className="bg-[#1E3A8A] text-white font-bold text-center">
                  <th className="py-2 px-3 border border-blue-500/50 w-32">実行時間</th>
                  <th className="py-2 px-3 border border-blue-500/50 w-32">曜日</th>
                  <th className="py-2 px-3 border border-blue-500/50 w-36">ポスト間隔</th>
                  <th className="py-2 px-3 border border-blue-500/50 w-36">投稿モード</th>
                  <th className="py-2 px-3 border border-blue-500/50 w-28">有効/無効</th>
                  <th className="py-2 px-3 border border-blue-500/50">メモ</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td className="p-1.5 bg-[#E8F1FF] border border-blue-300 text-center">
                    <input
                      type="text"
                      value={activeTheme.activeTimeRange}
                      onChange={(e) => handleUpdateActiveTheme({ activeTimeRange: e.target.value })}
                      placeholder="0:00-0:00"
                      className="w-full bg-transparent text-center font-bold text-[#1E3A8A] focus:bg-white focus:outline-none rounded py-1 px-1"
                    />
                  </td>
                  <td className="p-1.5 bg-[#E8F1FF] border border-blue-300 text-center">
                    <input
                      type="text"
                      value={activeTheme.weekdays}
                      onChange={(e) => handleUpdateActiveTheme({ weekdays: e.target.value })}
                      placeholder="毎日"
                      className="w-full bg-transparent text-center font-bold text-[#1E3A8A] focus:bg-white focus:outline-none rounded py-1 px-1"
                    />
                  </td>
                  <td className="p-1.5 bg-[#E8F1FF] border border-blue-300 text-center">
                    <input
                      type="text"
                      value={activeTheme.intervalRange}
                      onChange={(e) => handleUpdateActiveTheme({ intervalRange: e.target.value })}
                      placeholder="120~360分"
                      className="w-full bg-transparent text-center font-bold text-[#1E3A8A] focus:bg-white focus:outline-none rounded py-1 px-1"
                    />
                  </td>
                  <td className="p-1.5 bg-[#E8F1FF] border border-blue-300 text-center">
                    <select
                      value={activeTheme.tweetOrderMode}
                      onChange={(e) => handleUpdateActiveTheme({ tweetOrderMode: Number(e.target.value) })}
                      className="w-full bg-transparent text-center font-bold text-[#1E3A8A] focus:bg-white focus:outline-none rounded py-1 cursor-pointer"
                    >
                      <option value={1}>1: ランダム</option>
                      <option value={0}>0: 上から順</option>
                    </select>
                  </td>
                  <td
                    className={`p-1.5 border border-blue-300 text-center ${
                      activeTheme.isActive ? 'bg-[#DCFCE7]' : 'bg-[#FEE2E2]'
                    }`}
                  >
                    <select
                      value={activeTheme.isActive ? '有効' : '無効'}
                      onChange={(e) => handleUpdateActiveTheme({ isActive: e.target.value === '有効' })}
                      className={`w-full bg-transparent text-center font-bold focus:outline-none rounded py-1 cursor-pointer ${
                        activeTheme.isActive ? 'text-[#15803D]' : 'text-[#B91C1C]'
                      }`}
                    >
                      <option value="有効">有効</option>
                      <option value="無効">無効</option>
                    </select>
                  </td>
                  <td className="p-2 bg-[#F8FAFC] border border-blue-300 text-[11px] text-slate-600 leading-snug">
                    <input
                      type="text"
                      value={activeTheme.memo || DEFAULT_THEME_MEMO}
                      onChange={(e) => handleUpdateActiveTheme({ memo: e.target.value })}
                      className="w-full bg-transparent text-slate-600 focus:bg-white focus:outline-none rounded px-1 py-0.5"
                    />
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Post Table */}
      <div className="bg-neutral-900 border border-neutral-800 rounded-xl overflow-hidden shadow-sm">
        <div className="p-3 bg-neutral-950/90 border-b border-neutral-800 flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-2.5">
            <span className="text-xs font-bold text-neutral-200 flex items-center gap-2">
              {activeTheme.isAiPost ? (
                <Bot className="w-4 h-4 text-violet-400" />
              ) : (
                <FileSpreadsheet className="w-4 h-4 text-emerald-400" />
              )}
              {activeTheme.isAiPost
                ? `AIポスト「${activeTheme.name}」のプロンプト / テーマ指示文 (${activeTheme.tweets.length} 件)`
                : `テーマ「${activeTheme.name}」の投稿リスト (${activeTheme.tweets.length} 件)`}
            </span>
            {activeTheme.isAiPost && (
              <button
                type="button"
                onClick={handleResetAiTimestamps}
                className="flex items-center gap-1 px-2 py-0.5 rounded bg-violet-500/15 hover:bg-violet-500/25 text-violet-300 border border-violet-500/30 text-[11px] font-medium transition cursor-pointer"
                title="最終生成日時を空欄に戻し、0:上から順 モードで1行目から再開します"
              >
                <RotateCcw className="w-3 h-3" />
                生成日時クリア(1行目から)
              </button>
            )}
          </div>
          <div className="flex items-center gap-2 text-[11px] text-amber-300/90">
            <Info className="w-3.5 h-3.5 text-amber-400 flex-shrink-0" />
            <span>
              投稿時間: <code className="bg-neutral-800 px-1 rounded">7～10</code> /{' '}
              <code className="bg-neutral-800 px-1 rounded">22～2</code> /{' '}
              <code className="bg-neutral-800 px-1 rounded">7～10, 18～21</code> / 空白=通常稼働（時間外は即スキップ）
            </span>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left text-xs text-neutral-300 border-collapse">
            <thead
              className={`${
                activeTheme.isAiPost ? 'bg-[#5B21B6]' : 'bg-[#1E40AF]'
              } text-white border-b border-neutral-800 text-[11px] tracking-wider`}
            >
              <tr>
                <th className="py-2.5 px-3 w-12 text-center">No</th>
                <th className="py-2.5 px-4 min-w-[290px]">
                  {activeTheme.isAiPost ? 'AIプロンプト / テーマ指示文' : 'ツイート文章'}
                </th>
                <th className="py-2.5 px-3 min-w-[160px] bg-[#B45309] text-white text-center">
                  投稿時間
                </th>
                <th className="py-2.5 px-4 min-w-[190px]">画像パス</th>
                <th className="py-2.5 px-3 w-28 text-center">
                  {activeTheme.isAiPost ? '有効/無効' : 'ステータス'}
                </th>
                <th className="py-2.5 px-3 w-36 text-center">
                  {activeTheme.isAiPost ? '最終生成日時' : '投稿日時'}
                </th>
                {!activeTheme.isAiPost && (
                  <th className="py-2.5 px-3 min-w-[130px] bg-[#B45309] text-white text-center">
                    削除時間
                  </th>
                )}
                <th className="py-2.5 px-3 w-14 text-center">操作</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-neutral-800/60 font-sans">
              {activeTheme.tweets.length === 0 ? (
                <tr>
                  <td colSpan={activeTheme.isAiPost ? 7 : 8} className="py-8 text-center text-neutral-500">
                    登録されたツイートがありません。「ツイート追加」ボタンから登録してください。
                  </td>
                </tr>
              ) : (
                activeTheme.tweets.map((tweet, idx) => {
                  const charCount = calculateTwitterLength(tweet.text);
                  const isOverLimit = charCount > 140;
                  const hasPostTime = Boolean(tweet.post_time && tweet.post_time.trim());
                  const matchesNow = isTimeInRanges(tweet.post_time, now);

                  return (
                    <tr
                      key={tweet.id}
                      className={`hover:bg-neutral-800/40 transition group ${
                        tweet.status === 'posted' ? 'opacity-65' : ''
                      }`}
                    >
                      <td className="py-3 px-3 text-center font-mono text-neutral-400">
                        {idx + 1}
                      </td>

                      {/* ツイート文章 / AIプロンプト */}
                      <td className="py-2.5 px-4 align-top">
                        <textarea
                          rows={2}
                          value={tweet.text}
                          onChange={(e) => handleCellChange(tweet.id, 'text', e.target.value)}
                          placeholder={
                            activeTheme.isAiPost
                              ? 'AIへのテーマ指示文を入力（例: 朝の挨拶と豆知識を親しみやすく1件作成）'
                              : 'ツイート本文を入力（{A|B} や {月日}{曜日} タグも利用可）'
                          }
                          className="w-full bg-neutral-950/80 border border-neutral-800 rounded-lg p-2 text-xs text-neutral-100 placeholder-neutral-600 focus:border-sky-500 focus:outline-none resize-y leading-relaxed"
                        />
                        <div className="flex justify-end mt-1 px-1">
                          {activeTheme.isAiPost ? (
                            <span className="text-[10px] font-mono text-violet-300/80">
                              AI指示文 ({tweet.text.length}文字)
                            </span>
                          ) : (
                            <span
                              className={`text-[10px] font-mono px-1.5 py-0.2 rounded ${
                                isOverLimit ? 'bg-rose-500/20 text-rose-400 font-bold' : 'text-neutral-400'
                              }`}
                            >
                              {charCount}/140字
                            </span>
                          )}
                        </div>
                      </td>

                      {/* 投稿時間 (ツイート文章のすぐ右) */}
                      <td className="py-2.5 px-3 align-top bg-amber-950/10">
                        <div className="space-y-1">
                          <input
                            type="text"
                            value={tweet.post_time || ''}
                            onChange={(e) => handleCellChange(tweet.id, 'post_time', e.target.value)}
                            placeholder="例: 7～10 (空白=常時)"
                            className="w-full bg-neutral-950/90 border border-amber-500/30 rounded-lg py-1.5 px-2.5 text-xs text-center font-mono text-amber-200 placeholder-neutral-600 focus:border-amber-400 focus:outline-none"
                          />
                          <div className="text-center text-[10px]">
                            {!hasPostTime ? (
                              <span className="text-neutral-500">空白: 通常稼働</span>
                            ) : matchesNow ? (
                              <span className="text-emerald-400 font-medium">現在: 投稿対象内</span>
                            ) : (
                              <span className="text-amber-400 font-medium">現在: 時間外(即スキップ)</span>
                            )}
                          </div>
                        </div>
                      </td>

                      {/* 画像パス */}
                      <td className="py-2.5 px-4 align-top">
                        <div className="relative flex items-center">
                          <ImageIcon className="w-3.5 h-3.5 text-neutral-500 absolute left-2.5" />
                          <input
                            type="text"
                            value={tweet.image_path}
                            onChange={(e) => handleCellChange(tweet.id, 'image_path', e.target.value)}
                            placeholder="例: images/sample.jpg"
                            className="w-full bg-neutral-950/80 border border-neutral-800 rounded-lg py-1.5 pl-8 pr-2.5 text-xs font-mono text-neutral-200 placeholder-neutral-600 focus:border-sky-500 focus:outline-none"
                          />
                        </div>
                      </td>

                      {/* ステータス / 有効・無効 */}
                      <td className="py-3 px-3 text-center align-top">
                        {activeTheme.isAiPost ? (
                          <select
                            value={tweet.status === 'skipped' || tweet.status === 'failed' ? 'skipped' : 'pending'}
                            onChange={(e) => handleCellChange(tweet.id, 'status', e.target.value)}
                            className={`text-xs font-medium px-2 py-1 rounded-full border cursor-pointer focus:outline-none ${
                              tweet.status === 'skipped' || tweet.status === 'failed'
                                ? 'bg-rose-500/10 text-rose-400 border-rose-500/30'
                                : 'bg-emerald-500/10 text-emerald-400 border-emerald-500/30'
                            }`}
                          >
                            <option value="pending">有効</option>
                            <option value="skipped">無効</option>
                          </select>
                        ) : (
                          <select
                            value={tweet.status}
                            onChange={(e) => handleCellChange(tweet.id, 'status', e.target.value)}
                            className={`text-xs font-medium px-2 py-1 rounded-full border cursor-pointer focus:outline-none ${
                              tweet.status === 'pending'
                                ? 'bg-amber-500/10 text-amber-400 border-amber-500/30'
                                : tweet.status === 'posted'
                                ? 'bg-emerald-500/10 text-emerald-400 border-emerald-500/30'
                                : tweet.status === 'failed'
                                ? 'bg-rose-500/10 text-rose-400 border-rose-500/30'
                                : 'bg-neutral-800 text-neutral-400 border-neutral-700'
                            }`}
                          >
                            <option value="pending">未投稿</option>
                            <option value="posted">投稿済</option>
                            <option value="failed">失敗</option>
                            <option value="skipped">スキップ</option>
                          </select>
                        )}
                      </td>

                      {/* 投稿日時 */}
                      <td className="py-3 px-3 font-mono text-[11px] text-neutral-400 align-top text-center">
                        {tweet.posted_at ? (
                          <div className="flex items-center justify-center gap-1 text-neutral-400">
                            <Clock className="w-3 h-3 text-neutral-500 flex-shrink-0" />
                            <span className="truncate">{tweet.posted_at}</span>
                          </div>
                        ) : (
                          <span className="text-neutral-600">-</span>
                        )}
                      </td>

                      {/* 削除時間（固定ポスト個別指定） */}
                      {!activeTheme.isAiPost && (
                        <td className="py-2.5 px-3 align-top bg-amber-950/10">
                          <input
                            type="text"
                            value={tweet.delete_time || ''}
                            onChange={(e) => handleCellChange(tweet.id, 'delete_time', e.target.value)}
                            placeholder="空欄=自動削除設定"
                            className="w-full bg-neutral-950/90 border border-amber-500/30 rounded-lg py-1.5 px-2 text-xs text-center font-mono text-amber-200 placeholder-neutral-600 focus:border-amber-400 focus:outline-none"
                          />
                        </td>
                      )}

                      {/* 操作 */}
                      <td className="py-3 px-3 text-center align-top">
                        <div className="flex items-center justify-center gap-1">
                          <a
                            href={`https://twitter.com/intent/tweet?text=${encodeURIComponent(tweet.text)}`}
                            target="_blank"
                            rel="noopener noreferrer"
                            className="px-2 py-1 bg-sky-500/10 hover:bg-sky-500 text-sky-400 hover:text-neutral-950 border border-sky-500/30 rounded text-[11px] font-medium transition cursor-pointer flex items-center gap-1 whitespace-nowrap"
                            title="ブラウザでX投稿テスト"
                          >
                            <ExternalLink className="w-3 h-3" />
                            実ポスト
                          </a>
                          <button
                            onClick={() => handleDeleteRow(tweet.id)}
                            className="p-1 rounded text-neutral-500 hover:text-rose-400 hover:bg-neutral-800 transition cursor-pointer"
                            title="行を削除"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        {/* Footer guide */}
        <div className="bg-neutral-950/60 p-3 px-4 border-t border-neutral-800 flex flex-col sm:flex-row items-center justify-between text-xs text-neutral-400 gap-2">
          <div className="flex items-center gap-3">
            <span>
              未投稿:{' '}
              <strong className="text-amber-400 font-mono">
                {activeTheme.tweets.filter((t) => t.status === 'pending').length}
              </strong>{' '}
              件
            </span>
            <span>
              投稿済:{' '}
              <strong className="text-emerald-400 font-mono">
                {activeTheme.tweets.filter((t) => t.status === 'posted').length}
              </strong>{' '}
              件
            </span>
          </div>
          <div className="text-[11px] text-neutral-500">
            ※ 書き出しExcelは200行目まで色・罫線・条件付き書式を適用済みのため、Delete削除しても書式が消えません。
          </div>
        </div>
      </div>

      {showThemeExpander && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-neutral-900 border border-teal-500/40 rounded-xl w-full max-w-3xl shadow-2xl overflow-hidden">
            <div className="px-4 py-3 bg-teal-950/60 border-b border-teal-800/60 flex items-center justify-between">
              <div className="flex items-center gap-2 text-sm font-bold text-teal-200">
                <Shuffle className="w-4 h-4 text-teal-400" />
                テーマ一覧 (A〜H) を交互ループ行へ一括展開
              </div>
              <button
                type="button"
                onClick={() => setShowThemeExpander(false)}
                className="p-1 text-neutral-400 hover:text-white rounded cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <p className="text-neutral-300 leading-relaxed">
                「<code className="bg-neutral-800 px-1 rounded">### A. テーマ名</code>」＋「
                <code className="bg-neutral-800 px-1 rounded">- 箇条書き</code>」形式（またはプロンプト全文）を貼り付けると、
                <strong className="text-teal-300">A1 → B1 → … → H1 → A2 → … → H5</strong> の交互順に展開します。
                投稿モードを「0: 上から順」にすると最終行の次は自動で1行目へ戻ってループします。
              </p>
              <textarea
                rows={10}
                value={expanderSourceText}
                onChange={(e) => setExpanderSourceText(e.target.value)}
                placeholder={'## 5. 発信テーマ\n### A. 基礎知識\n- 項目1\n- 項目2\n...'}
                className="w-full bg-neutral-950 border border-neutral-700 rounded-lg p-3 text-xs text-neutral-100 font-mono focus:border-teal-500 focus:outline-none resize-y"
              />
              <div className="space-y-1.5 text-neutral-300">
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={expanderSetSequential}
                    onChange={(e) => setExpanderSetSequential(e.target.checked)}
                  />
                  投稿モードを自動で「0: 上から順」にする（順番ループ用）
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={expanderCleanPrompt}
                    onChange={(e) => setExpanderCleanPrompt(e.target.checked)}
                  />
                  上段「09. 投稿作成ルール・構成」内の「5. 発信テーマ」一覧を「指定された1テーマのみ使う」指示へ自動整理する
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={expanderReplaceRows}
                    onChange={(e) => setExpanderReplaceRows(e.target.checked)}
                  />
                  現在の下段リストを置き換える（OFFで末尾に追加）
                </label>
              </div>
              <div
                className={`p-2.5 rounded-lg border text-xs ${
                  expanderPreview.prompts.length > 0
                    ? 'bg-emerald-950/30 border-emerald-700/50 text-emerald-300'
                    : 'bg-neutral-950 border-neutral-800 text-neutral-400'
                }`}
              >
                {expanderPreview.prompts.length > 0 ? (
                  <div>
                    <div className="font-bold">
                      ✅ {expanderPreview.categories.length}カテゴリ × 交互順 = 計 {expanderPreview.prompts.length} 行を展開可能
                    </div>
                    <div className="text-[11px] text-emerald-200/80 mt-1 truncate">
                      例1: {expanderPreview.prompts[0]?.replace(/\n/g, ' / ')}
                    </div>
                    {expanderPreview.prompts[1] && (
                      <div className="text-[11px] text-emerald-200/80 truncate">
                        例2: {expanderPreview.prompts[1]?.replace(/\n/g, ' / ')}
                      </div>
                    )}
                  </div>
                ) : (
                  <span>展開するテーマテキストを入力してください。</span>
                )}
              </div>
            </div>
            <div className="px-4 py-3 bg-neutral-950/80 border-t border-neutral-800 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowThemeExpander(false)}
                className="px-3 py-1.5 rounded-lg bg-neutral-800 hover:bg-neutral-700 text-neutral-300 text-xs cursor-pointer"
              >
                キャンセル
              </button>
              <button
                type="button"
                disabled={expanderPreview.prompts.length === 0}
                onClick={handleApplyExpandedThemes}
                className="px-4 py-1.5 rounded-lg bg-teal-600 hover:bg-teal-500 disabled:opacity-40 text-white font-bold text-xs cursor-pointer"
              >
                {expanderPreview.prompts.length}件を交互順で反映
              </button>
            </div>
          </div>
        </div>
      )}

      {showAutoDeleteModal && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-neutral-900 border border-rose-500/40 rounded-xl w-full max-w-4xl shadow-2xl overflow-hidden">
            <div className="px-4 py-3 bg-rose-950/50 border-b border-rose-800/60 flex items-center justify-between">
              <div className="flex items-center gap-2 text-sm font-bold text-rose-200">
                <Trash2 className="w-4 h-4 text-rose-400" />
                自動ポスト削除設定（シート「自動削除設定」へ保存）
              </div>
              <button
                type="button"
                onClick={() => setShowAutoDeleteModal(false)}
                className="p-1 text-neutral-400 hover:text-white rounded cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <p className="text-neutral-300 leading-relaxed">
                投稿後に指定時間経過で自動的に自分の投稿を削除します。固定ポストの各行で「削除時間」が空欄のときは下の「固定ポスト自動削除」、AIポストは「AIポスト自動削除」の設定が適用されます。
              </p>
              <div className="overflow-x-auto border border-neutral-800 rounded-lg">
                <table className="w-full text-xs border-collapse min-w-[780px]">
                  <thead>
                    <tr className="bg-slate-800 text-white text-center font-bold">
                      <th className="py-2 px-3 border border-slate-700 w-44">自動削除アクション</th>
                      <th className="py-2 px-3 border border-slate-700">対象説明</th>
                      <th className="py-2 px-2 border border-slate-700 bg-rose-900 w-32">自動削除(1/0)</th>
                      <th className="py-2 px-2 border border-slate-700 bg-teal-800 w-24">最小時間</th>
                      <th className="py-2 px-2 border border-slate-700 bg-teal-800 w-24">最大時間</th>
                      <th className="py-2 px-2 border border-slate-700 bg-sky-800 w-28">最大件数(0=全)</th>
                      <th className="py-2 px-2 border border-slate-700 bg-amber-700 w-24">時間単位</th>
                    </tr>
                  </thead>
                  <tbody>
                    {autoDeleteRules.map((rule) => (
                      <tr key={rule.kind} className="border-t border-neutral-800 bg-neutral-950/60">
                        <td className="p-2.5 font-bold text-neutral-100 border-r border-neutral-800">
                          {rule.action}
                        </td>
                        <td className="p-2.5 text-neutral-400 border-r border-neutral-800">
                          {rule.description}
                        </td>
                        <td className="p-2 text-center border-r border-neutral-800 bg-rose-950/20">
                          <select
                            value={rule.enabled}
                            onChange={(e) =>
                              handleUpdateAutoDeleteRule(rule.kind, { enabled: Number(e.target.value) === 1 ? 1 : 0 })
                            }
                            className="w-full bg-neutral-900 border border-rose-500/40 rounded py-1 px-2 text-center font-bold text-rose-200 cursor-pointer"
                          >
                            <option value={1}>1 (ON)</option>
                            <option value={0}>0 (OFF)</option>
                          </select>
                        </td>
                        <td className="p-2 text-center border-r border-neutral-800 bg-teal-950/20">
                          <input
                            type="number"
                            min={0}
                            value={rule.minTime}
                            onChange={(e) =>
                              handleUpdateAutoDeleteRule(rule.kind, {
                                minTime: Math.max(0, Number(e.target.value) || 0),
                              })
                            }
                            className="w-full bg-neutral-900 border border-teal-500/40 rounded py-1 px-2 text-center font-mono font-bold text-teal-200"
                          />
                        </td>
                        <td className="p-2 text-center border-r border-neutral-800 bg-teal-950/20">
                          <input
                            type="number"
                            min={0}
                            value={rule.maxTime}
                            onChange={(e) =>
                              handleUpdateAutoDeleteRule(rule.kind, {
                                maxTime: Math.max(0, Number(e.target.value) || 0),
                              })
                            }
                            className="w-full bg-neutral-900 border border-teal-500/40 rounded py-1 px-2 text-center font-mono font-bold text-teal-200"
                          />
                        </td>
                        <td className="p-2 text-center border-r border-neutral-800 bg-sky-950/20">
                          <input
                            type="number"
                            min={0}
                            value={rule.maxCount}
                            onChange={(e) =>
                              handleUpdateAutoDeleteRule(rule.kind, {
                                maxCount: Math.max(0, Number(e.target.value) || 0),
                              })
                            }
                            className="w-full bg-neutral-900 border border-sky-500/40 rounded py-1 px-2 text-center font-mono font-bold text-sky-200"
                          />
                        </td>
                        <td className="p-2 text-center bg-amber-950/20">
                          <select
                            value={rule.unit}
                            onChange={(e) =>
                              handleUpdateAutoDeleteRule(rule.kind, {
                                unit: e.target.value as '分' | '秒' | '時間',
                              })
                            }
                            className="w-full bg-neutral-900 border border-amber-500/40 rounded py-1 px-2 text-center font-bold text-amber-200 cursor-pointer"
                          >
                            <option value="分">分</option>
                            <option value="秒">秒</option>
                            <option value="時間">時間</option>
                          </select>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
            <div className="px-4 py-3 bg-neutral-950/80 border-t border-neutral-800 flex justify-end">
              <button
                type="button"
                onClick={() => setShowAutoDeleteModal(false)}
                className="px-4 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-500 text-white font-bold text-xs cursor-pointer"
              >
                閉じる
              </button>
            </div>
          </div>
        </div>
      )}

      {showAccountSettingsModal && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-neutral-900 border border-amber-500/40 rounded-xl w-full max-w-5xl max-h-[90vh] flex flex-col shadow-2xl overflow-hidden">
            <div className="px-4 py-3 bg-amber-950/60 border-b border-amber-800/60 flex items-center justify-between flex-shrink-0">
              <div className="flex items-center gap-2 text-sm font-bold text-amber-200">
                <Sliders className="w-4 h-4 text-amber-400" />
                アカウント設定（シート「アカウント設定」へ保存）
              </div>
              <button
                type="button"
                onClick={() => setShowAccountSettingsModal(false)}
                className="p-1 text-neutral-400 hover:text-white rounded cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-4 text-xs overflow-y-auto">
              {/* Section 1: 検知・ログアウト対策設定 */}
              <div className="border border-indigo-700/50 rounded-lg overflow-hidden">
                <div className="bg-[#1E1B4B] px-3 py-2 font-bold text-white">
                  【検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）】
                </div>
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-800 text-white font-bold">
                      <th className="py-2 px-3 text-left border-b border-slate-700 w-64">検知対策項目</th>
                      <th className="py-2 px-3 text-right bg-[#312E81] border-b border-slate-700 w-36">設定値 (1=ON/0=OFF)</th>
                      <th className="py-2 px-3 text-left border-b border-slate-700">機能の説明・動作仕様</th>
                    </tr>
                  </thead>
                  <tbody>
                    {DETECTION_COUNTERMEASURE_DEFS.map((d) => {
                      const val = accountSettings[d.key];
                      return (
                        <tr key={d.key} className="border-t border-neutral-800 bg-neutral-950/70">
                          <td className="p-2.5 font-semibold text-indigo-200 border-r border-neutral-800 bg-indigo-950/30">
                            {d.label}
                          </td>
                          <td className="p-2 border-r border-neutral-800 text-right">
                            <select
                              value={val}
                              onChange={(e) =>
                                handleUpdateAccountSettings({ [d.key]: Number(e.target.value) === 0 ? 0 : 1 } as any)
                              }
                              className="w-full bg-neutral-900 border border-indigo-500/40 rounded py-1 px-2 text-right font-bold text-amber-100 cursor-pointer"
                            >
                              <option value={1}>1=ON</option>
                              <option value={0}>0=OFF</option>
                            </select>
                          </td>
                          <td className="p-2.5 text-neutral-300 leading-relaxed">{d.description}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              {/* Section 2: AI生成・スキップ時動作設定 */}
              <div className="border border-amber-700/50 rounded-lg overflow-hidden">
                <div className="bg-[#7C2D12] px-3 py-2 font-bold text-white">
                  【AI生成・スキップ時動作設定（再試行回数・スキップ時待機時間・DB登録）】
                </div>
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-800 text-white font-bold">
                      <th className="py-2 px-3 text-left border-b border-slate-700 w-64">スキップ・再試行項目</th>
                      <th className="py-2 px-3 text-right bg-[#9A3412] border-b border-slate-700 w-36">設定値</th>
                      <th className="py-2 px-3 text-left border-b border-slate-700">機能の説明・動作仕様</th>
                    </tr>
                  </thead>
                  <tbody>
                    {AI_SKIP_SETTING_DEFS.map((d) => {
                      const val = accountSettings[d.key];
                      return (
                        <tr key={d.key} className="border-t border-neutral-800 bg-neutral-950/70">
                          <td className="p-2.5 font-semibold text-amber-200 border-r border-neutral-800 bg-amber-950/25">
                            {d.label}
                          </td>
                          <td className="p-2 border-r border-neutral-800 text-right">
                            {d.type === 'flag' ? (
                              <select
                                value={val}
                                onChange={(e) =>
                                  handleUpdateAccountSettings({ [d.key]: Number(e.target.value) === 0 ? 0 : 1 } as any)
                                }
                                className="w-full bg-neutral-900 border border-amber-500/40 rounded py-1 px-2 text-right font-bold text-amber-100 cursor-pointer"
                              >
                                <option value={1}>1=ON</option>
                                <option value={0}>0=OFF</option>
                              </select>
                            ) : d.type === 'int' ? (
                              <input
                                type="number"
                                min={1}
                                max={10}
                                value={val}
                                onChange={(e) =>
                                  handleUpdateAccountSettings({
                                    [d.key]: Math.max(1, Math.min(10, Math.round(Number(e.target.value) || 3))),
                                  } as any)
                                }
                                className="w-full bg-neutral-900 border border-amber-500/40 rounded py-1 px-2 text-right font-mono font-bold text-amber-200"
                              />
                            ) : (
                              <input
                                type="number"
                                min={0}
                                step={0.5}
                                value={val}
                                onChange={(e) =>
                                  handleUpdateAccountSettings({
                                    [d.key]: Math.max(0, Number(e.target.value) || 0),
                                  } as any)
                                }
                                className="w-full bg-neutral-900 border border-amber-500/40 rounded py-1 px-2 text-right font-mono font-bold text-amber-200"
                              />
                            )}
                          </td>
                          <td className="p-2.5 text-neutral-300 leading-relaxed">{d.description}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
            <div className="px-4 py-3 bg-neutral-950/80 border-t border-neutral-800 flex justify-end flex-shrink-0">
              <button
                type="button"
                onClick={() => setShowAccountSettingsModal(false)}
                className="px-4 py-1.5 rounded-lg bg-amber-600 hover:bg-amber-500 text-white font-bold text-xs cursor-pointer"
              >
                閉じる
              </button>
            </div>
          </div>
        </div>
      )}

      {showAiNgWordsModal && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-neutral-900 border border-red-500/40 rounded-xl w-full max-w-4xl max-h-[90vh] flex flex-col shadow-2xl overflow-hidden">
            <div className="px-4 py-3 bg-red-950/60 border-b border-red-800/60 flex items-center justify-between flex-shrink-0">
              <div className="flex items-center gap-2 text-sm font-bold text-red-200">
                <ShieldAlert className="w-4 h-4 text-red-400" />
                AI出力NG語句（シート「AI出力NG語句」へ保存）
              </div>
              <button
                type="button"
                onClick={() => setShowAiNgWordsModal(false)}
                className="p-1 text-neutral-400 hover:text-white rounded cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-xs overflow-y-auto">
              <div className="flex flex-wrap items-center gap-2 bg-neutral-950 border border-neutral-800 p-2.5 rounded-lg">
                <input
                  type="text"
                  value={newNgWordDraft}
                  onChange={(e) => setNewNgWordDraft(e.target.value)}
                  placeholder="新しいNG語句を入力（例: お手伝いできません）"
                  className="flex-1 min-w-[200px] bg-neutral-900 border border-red-500/30 rounded px-2.5 py-1.5 text-neutral-100 focus:border-red-400 focus:outline-none"
                />
                <input
                  type="text"
                  value={newNgMemoDraft}
                  onChange={(e) => setNewNgMemoDraft(e.target.value)}
                  placeholder="メモ・備考（任意）"
                  className="w-52 bg-neutral-900 border border-neutral-700 rounded px-2.5 py-1.5 text-neutral-200 focus:border-red-400 focus:outline-none"
                />
                <button
                  type="button"
                  onClick={() => {
                    const w = newNgWordDraft.trim();
                    if (!w) return;
                    handleUpdateAiNgWordsList([
                      ...aiNgWordsList,
                      { word: w, enabled: 1, memo: newNgMemoDraft.trim() },
                    ]);
                    setNewNgWordDraft('');
                    setNewNgMemoDraft('');
                  }}
                  className="px-3 py-1.5 rounded bg-emerald-600 hover:bg-emerald-500 text-white font-bold cursor-pointer"
                >
                  ＋ 追加
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const existing = new Set(aiNgWordsList.map((r) => r.word.trim().toLowerCase()));
                    const merged = [...aiNgWordsList];
                    DEFAULT_AI_NG_WORDS_LIST.forEach((d) => {
                      if (!existing.has(d.word.trim().toLowerCase())) {
                        merged.push({ ...d });
                      }
                    });
                    handleUpdateAiNgWordsList(merged);
                  }}
                  className="px-3 py-1.5 rounded bg-neutral-800 hover:bg-neutral-700 text-neutral-200 border border-neutral-700 cursor-pointer"
                >
                  既定11件を補完
                </button>
              </div>

              <div className="border border-neutral-800 rounded-lg overflow-hidden">
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-[#991B1B] text-white font-bold">
                      <th className="py-2 px-3 text-left border-r border-red-800">NG語句（AI出力に含まれたらスキップ）</th>
                      <th className="py-2 px-3 text-center border-r border-red-800 w-36">有効(1=ON/0=OFF)</th>
                      <th className="py-2 px-3 text-left border-r border-red-800">メモ・備考</th>
                      <th className="py-2 px-2 text-center w-14">削除</th>
                    </tr>
                  </thead>
                  <tbody>
                    {aiNgWordsList.map((item, idx) => (
                      <tr key={idx} className="border-t border-neutral-800 bg-neutral-950/60">
                        <td className="p-1.5 border-r border-neutral-800 bg-red-950/15">
                          <input
                            type="text"
                            value={item.word}
                            onChange={(e) => {
                              const next = [...aiNgWordsList];
                              next[idx] = { ...item, word: e.target.value };
                              handleUpdateAiNgWordsList(next);
                            }}
                            className="w-full bg-transparent text-neutral-100 px-2 py-1 rounded focus:bg-neutral-900 focus:outline-none"
                          />
                        </td>
                        <td className="p-1.5 border-r border-neutral-800 text-center">
                          <select
                            value={item.enabled}
                            onChange={(e) => {
                              const next = [...aiNgWordsList];
                              next[idx] = { ...item, enabled: Number(e.target.value) === 0 ? 0 : 1 };
                              handleUpdateAiNgWordsList(next);
                            }}
                            className="w-full bg-neutral-900 border border-red-500/30 rounded py-1 px-2 text-right font-bold text-red-100 cursor-pointer"
                          >
                            <option value={1}>1=ON</option>
                            <option value={0}>0=OFF</option>
                          </select>
                        </td>
                        <td className="p-1.5 border-r border-neutral-800">
                          <input
                            type="text"
                            value={item.memo}
                            onChange={(e) => {
                              const next = [...aiNgWordsList];
                              next[idx] = { ...item, memo: e.target.value };
                              handleUpdateAiNgWordsList(next);
                            }}
                            className="w-full bg-transparent text-neutral-300 px-2 py-1 rounded focus:bg-neutral-900 focus:outline-none"
                          />
                        </td>
                        <td className="p-1.5 text-center">
                          <button
                            type="button"
                            onClick={() => handleUpdateAiNgWordsList(aiNgWordsList.filter((_, i) => i !== idx))}
                            className="p-1 text-neutral-500 hover:text-red-400 cursor-pointer"
                            title="削除"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
            <div className="px-4 py-3 bg-neutral-950/80 border-t border-neutral-800 flex justify-end flex-shrink-0">
              <button
                type="button"
                onClick={() => setShowAiNgWordsModal(false)}
                className="px-4 py-1.5 rounded-lg bg-red-700 hover:bg-red-600 text-white font-bold text-xs cursor-pointer"
              >
                閉じる
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
