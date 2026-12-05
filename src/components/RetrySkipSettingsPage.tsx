import React, { useState, useEffect } from 'react';
import { AccountInfo, RetrySkipSettingsConfig } from '../types';
import {
  DEFAULT_RETRY_SKIP_SETTINGS,
  RETRY_SKIP_SETTING_DEFS,
  formatOnOffLabel,
  normalizeRetrySkipSettings,
} from '../utils/spintax';
import {
  RefreshCw,
  Database,
  Timer,
  ShieldBan,
  RotateCcw,
  Users,
  FileSpreadsheet,
  Save,
  CheckCircle2,
  Trash2,
} from 'lucide-react';

interface RetrySkipSettingsPageProps {
  currentAccount: AccountInfo;
  onUpdateRetrySkipSettings: (accountId: string, config: RetrySkipSettingsConfig) => void;
  onApplyToAllAccounts: (config: RetrySkipSettingsConfig) => void;
  onClearSkipDb?: (accountId: string) => void;
  onExportAccountExcel: () => void;
  onNavigateToNgWords: () => void;
  onLog: (level: 'INFO' | 'SUCCESS' | 'WARN' | 'ERROR', message: string) => void;
}

export const RetrySkipSettingsPage: React.FC<RetrySkipSettingsPageProps> = ({
  currentAccount,
  onUpdateRetrySkipSettings,
  onApplyToAllAccounts,
  onClearSkipDb,
  onExportAccountExcel,
  onNavigateToNgWords,
  onLog,
}) => {
  const [config, setConfig] = useState<RetrySkipSettingsConfig>(() =>
    normalizeRetrySkipSettings(currentAccount.retrySkipSettings)
  );
  const [minText, setMinText] = useState<string>(String(config.skipWaitMinMinutes));
  const [maxText, setMaxText] = useState<string>(String(config.skipWaitMaxMinutes));
  const [retryCountText, setRetryCountText] = useState<string>(String(config.sameAiRetryCount));
  const [savedNotice, setSavedNotice] = useState(false);

  useEffect(() => {
    const norm = normalizeRetrySkipSettings(currentAccount.retrySkipSettings);
    setConfig(norm);
    setMinText(String(norm.skipWaitMinMinutes));
    setMaxText(String(norm.skipWaitMaxMinutes));
    setRetryCountText(String(norm.sameAiRetryCount));
    setSavedNotice(false);
  }, [currentAccount.id, currentAccount.retrySkipSettings]);

  const commitNumericConfig = (partial?: Partial<RetrySkipSettingsConfig>): RetrySkipSettingsConfig => {
    const parsedCount = Math.max(1, Math.min(20, Math.floor(Number(retryCountText) || 3)));
    const parsedMin = Math.max(0, Number(minText) || 0);
    const parsedMax = Math.max(0, Number(maxText) || 0);
    const next = normalizeRetrySkipSettings({
      ...config,
      sameAiRetryCount: parsedCount,
      skipWaitMinMinutes: parsedMin,
      skipWaitMaxMinutes: parsedMax,
      ...(partial || {}),
    });
    setConfig(next);
    setRetryCountText(String(next.sameAiRetryCount));
    setMinText(String(next.skipWaitMinMinutes));
    setMaxText(String(next.skipWaitMaxMinutes));
    return next;
  };

  const handleToggleBool = (key: 'sameAiRetry' | 'registerSkipDb' | 'aiNgCheck') => {
    const next = commitNumericConfig({ [key]: !config[key] });
    onUpdateRetrySkipSettings(currentAccount.id, next);
    setSavedNotice(true);
  };

  const handleSave = () => {
    const next = commitNumericConfig();
    onUpdateRetrySkipSettings(currentAccount.id, next);
    setSavedNotice(true);
    onLog(
      'SUCCESS',
      `🔁 [@${currentAccount.id}] 『スキップ・再試行設定』を保存しました（同一AI再試行:${next.sameAiRetry ? `${next.sameAiRetryCount}回` : 'OFF'} / 待機:${next.skipWaitMinMinutes}〜${next.skipWaitMaxMinutes}分 / DB登録:${next.registerSkipDb ? 'ON' : 'OFF'} / NGチェック:${next.aiNgCheck ? 'ON' : 'OFF'}）。`
    );
  };

  const handleResetDefaults = () => {
    const next = { ...DEFAULT_RETRY_SKIP_SETTINGS };
    setConfig(next);
    setRetryCountText(String(next.sameAiRetryCount));
    setMinText(String(next.skipWaitMinMinutes));
    setMaxText(String(next.skipWaitMaxMinutes));
    onUpdateRetrySkipSettings(currentAccount.id, next);
    setSavedNotice(true);
    onLog('INFO', `🔄 [@${currentAccount.id}] 『スキップ・再試行設定』を初期値に戻しました。`);
  };

  return (
    <div className="space-y-4 text-xs">
      {/* Header Card */}
      <div className="bg-zinc-900 border border-amber-500/30 rounded-xl p-5 shadow-sm">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="flex items-start gap-2.5">
            <div className="p-2 rounded-lg bg-amber-950/90 border border-amber-500/40 text-amber-300 mt-0.5">
              <RefreshCw className="w-5 h-5" />
            </div>
            <div>
              <h2 className="text-sm font-bold text-white flex items-center gap-2">
                <span>スキップ・再試行設定（別ページ登録）</span>
                <span className="px-2 py-0.5 rounded bg-amber-950 text-amber-200 border border-amber-500/40 text-[10px]">
                  対象: @{currentAccount.id}
                </span>
              </h2>
              <p className="text-zinc-400 text-[11px] mt-0.5">
                Excelシート「<span className="text-amber-300 font-semibold">スキップ・再試行設定</span>」専用の管理画面です。検知対策とは独立して再試行回数・スキップ待機時間・DB登録・NG語句チェックを管理できます。
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              onClick={onNavigateToNgWords}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-rose-950/70 hover:bg-rose-900/70 text-rose-200 border border-rose-500/40 rounded-lg cursor-pointer transition-colors"
            >
              <ShieldBan className="w-3.5 h-3.5" />
              <span>AI出力NG語句ページへ</span>
            </button>
            <button
              onClick={handleResetDefaults}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-zinc-800 hover:bg-zinc-700 text-zinc-200 border border-zinc-700 rounded-lg cursor-pointer transition-colors"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>初期値に戻す</span>
            </button>
            <button
              onClick={() => {
                const next = commitNumericConfig();
                onApplyToAllAccounts(next);
              }}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-amber-950/80 hover:bg-amber-900 text-amber-200 border border-amber-500/40 rounded-lg cursor-pointer transition-colors"
            >
              <Users className="w-3.5 h-3.5" />
              <span>全アカウントへ一括適用</span>
            </button>
            <button
              onClick={handleSave}
              className="flex items-center gap-1.5 px-3.5 py-1.5 bg-amber-600 hover:bg-amber-500 text-white font-bold rounded-lg cursor-pointer transition-colors shadow-sm"
            >
              <Save className="w-3.5 h-3.5" />
              <span>保存</span>
            </button>
            <button
              onClick={onExportAccountExcel}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-emerald-700 hover:bg-emerald-600 text-white font-semibold rounded-lg cursor-pointer transition-colors"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>{currentAccount.id}.xlsx 出力</span>
            </button>
          </div>
        </div>

        {savedNotice && (
          <div className="mt-3 px-3 py-2 rounded-lg bg-emerald-950/50 border border-emerald-600/40 text-emerald-300 flex items-center gap-2 text-[11px]">
            <CheckCircle2 className="w-4 h-4 shrink-0" />
            <span>@{currentAccount.id} のスキップ・再試行設定を反映しました。</span>
          </div>
        )}
      </div>

      {/* Main Table matching screenshot colors */}
      <div className="bg-zinc-900 border border-zinc-800 rounded-xl overflow-hidden shadow-sm">
        <div className="bg-amber-950/90 px-4 py-2.5 border-b border-amber-700/50 flex items-center justify-between">
          <span className="font-bold text-amber-100 text-xs">
            【AI生成・スキップ時動作設定（再試行回数・スキップ時待機時間・DB登録）】
          </span>
          <span className="text-[11px] text-amber-200/80">
            小数の待機時間（例: 0.5分 = 30秒）も設定可能
          </span>
        </div>

        <div className="divide-y divide-zinc-800">
          {RETRY_SKIP_SETTING_DEFS.map((def) => {
            const val = config[def.key];
            return (
              <div
                key={def.key}
                className={`p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4 transition-colors ${
                  def.highlightPink ? 'bg-rose-950/20 hover:bg-rose-950/30' : 'hover:bg-zinc-800/30'
                }`}
              >
                <div className="flex items-start gap-3 lg:w-80 shrink-0">
                  <div
                    className={`p-2 rounded-lg border mt-0.5 shrink-0 ${
                      def.highlightPink
                        ? 'bg-rose-950/90 border-rose-500/40 text-rose-300'
                        : 'bg-amber-950/80 border-amber-500/30 text-amber-300'
                    }`}
                  >
                    {def.key === 'registerSkipDb' ? (
                      <Database className="w-4 h-4" />
                    ) : def.key === 'aiNgCheck' ? (
                      <ShieldBan className="w-4 h-4" />
                    ) : def.key.includes('Wait') ? (
                      <Timer className="w-4 h-4" />
                    ) : (
                      <RefreshCw className="w-4 h-4" />
                    )}
                  </div>
                  <div>
                    <div
                      className={`font-bold text-xs ${
                        def.highlightPink ? 'text-rose-200' : 'text-amber-100'
                      }`}
                    >
                      {def.excelLabel}
                    </div>
                    <div className="text-[11px] text-zinc-400 mt-0.5">{def.shortTitle}</div>
                  </div>
                </div>

                <div className="flex-1 text-[11px] text-zinc-300 leading-relaxed bg-zinc-950/70 border border-zinc-800/80 rounded-lg px-3.5 py-2.5">
                  {def.description}
                </div>

                <div className="flex items-center justify-end gap-2 lg:w-44 shrink-0">
                  {def.valueType === 'bool' ? (
                    <button
                      onClick={() => handleToggleBool(def.key as 'sameAiRetry' | 'registerSkipDb' | 'aiNgCheck')}
                      className={`w-full lg:w-36 px-3.5 py-2 rounded-lg font-bold text-xs border transition-all cursor-pointer flex items-center justify-center gap-2 ${
                        Boolean(val)
                          ? 'bg-emerald-950/80 hover:bg-emerald-900/80 text-emerald-300 border-emerald-500/50 shadow-sm'
                          : 'bg-zinc-950 hover:bg-zinc-800 text-zinc-300 border-zinc-700'
                      }`}
                    >
                      <span
                        className={`w-2 h-2 rounded-full ${
                          Boolean(val) ? 'bg-emerald-400' : 'bg-zinc-500'
                        }`}
                      />
                      <span>{formatOnOffLabel(Boolean(val))}</span>
                    </button>
                  ) : def.valueType === 'int' ? (
                    <div className="flex items-center gap-2 w-full lg:w-36">
                      <input
                        type="number"
                        min={1}
                        max={20}
                        step={1}
                        value={retryCountText}
                        onChange={(e) => setRetryCountText(e.target.value)}
                        onBlur={handleSave}
                        className="w-full px-3 py-2 bg-zinc-950 border border-zinc-700 rounded-lg text-white font-bold text-right focus:outline-none focus:border-amber-500"
                      />
                      <span className="text-zinc-400 font-semibold shrink-0">{def.unitLabel}</span>
                    </div>
                  ) : (
                    <div className="flex items-center gap-2 w-full lg:w-36">
                      <input
                        type="number"
                        min={0}
                        max={1440}
                        step={0.1}
                        value={def.key === 'skipWaitMinMinutes' ? minText : maxText}
                        onChange={(e) =>
                          def.key === 'skipWaitMinMinutes'
                            ? setMinText(e.target.value)
                            : setMaxText(e.target.value)
                        }
                        onBlur={handleSave}
                        className="w-full px-3 py-2 bg-zinc-950 border border-zinc-700 rounded-lg text-white font-bold text-right focus:outline-none focus:border-amber-500"
                      />
                      <span className="text-zinc-400 font-semibold shrink-0">{def.unitLabel}</span>
                    </div>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      </div>

      {/* Skip DB Info Box */}
      <div className="bg-zinc-900 border border-zinc-800 rounded-xl p-4 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5">
          <Database className="w-4 h-4 text-amber-400 shrink-0" />
          <div className="text-[11px] text-zinc-300">
            <span className="font-bold text-white">スキップ履歴DB仕様（Windows実行時 SQLite連携）:</span>{' '}
            「スキップ時DB登録」が <span className="text-emerald-300 font-bold">1=ON</span> の場合、スキップした対象を{' '}
            <code className="px-1.5 py-0.5 rounded bg-zinc-950 border border-zinc-800 text-amber-300">
              chrome_profiles/{currentAccount.id}/skip_history.db
            </code>{' '}
            に保存し次回巡回から自動除外します。<span className="text-zinc-400">0=OFF の間はDB登録せず次回も再試行可能です。</span>
          </div>
        </div>
        {onClearSkipDb && (
          <button
            onClick={() => onClearSkipDb(currentAccount.id)}
            className="flex items-center gap-1.5 px-3 py-1.5 bg-zinc-800 hover:bg-rose-950/70 text-zinc-300 hover:text-rose-200 border border-zinc-700 hover:border-rose-500/40 rounded-lg cursor-pointer text-[11px] transition-colors"
          >
            <Trash2 className="w-3.5 h-3.5" />
            <span>スキップ状態をリセット</span>
          </button>
        )}
      </div>
    </div>
  );
};
