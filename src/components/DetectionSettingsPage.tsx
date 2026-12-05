import React, { useState, useEffect } from 'react';
import { AccountInfo, DetectionSettingsConfig } from '../types';
import {
  DEFAULT_DETECTION_SETTINGS,
  DETECTION_SETTING_DEFS,
  formatOnOffLabel,
  normalizeDetectionSettings,
} from '../utils/spintax';
import {
  ShieldCheck,
  Monitor,
  Lock,
  ShieldAlert,
  PlayCircle,
  Clock,
  RotateCcw,
  Users,
  FileSpreadsheet,
  Save,
  CheckCircle2,
} from 'lucide-react';

interface DetectionSettingsPageProps {
  currentAccount: AccountInfo;
  onUpdateDetectionSettings: (accountId: string, config: DetectionSettingsConfig) => void;
  onApplyToAllAccounts: (config: DetectionSettingsConfig) => void;
  onExportAccountExcel: () => void;
  onLog: (level: 'INFO' | 'SUCCESS' | 'WARN' | 'ERROR', message: string) => void;
}

const KEY_ICONS: Record<keyof DetectionSettingsConfig, React.ReactNode> = {
  showBrowser: <Monitor className="w-4 h-4 text-indigo-300" />,
  concurrentGuard: <Lock className="w-4 h-4 text-indigo-300" />,
  stealthConsistency: <ShieldAlert className="w-4 h-4 text-indigo-300" />,
  startupWarmup: <PlayCircle className="w-4 h-4 text-indigo-300" />,
  idleWarmup: <Clock className="w-4 h-4 text-indigo-300" />,
};

export const DetectionSettingsPage: React.FC<DetectionSettingsPageProps> = ({
  currentAccount,
  onUpdateDetectionSettings,
  onApplyToAllAccounts,
  onExportAccountExcel,
  onLog,
}) => {
  const [config, setConfig] = useState<DetectionSettingsConfig>(() =>
    normalizeDetectionSettings(currentAccount.detectionSettings)
  );
  const [savedNotice, setSavedNotice] = useState(false);

  useEffect(() => {
    setConfig(normalizeDetectionSettings(currentAccount.detectionSettings));
    setSavedNotice(false);
  }, [currentAccount.id, currentAccount.detectionSettings]);

  const activeCount = DETECTION_SETTING_DEFS.filter((d) => config[d.key]).length;

  const handleToggle = (key: keyof DetectionSettingsConfig) => {
    const next = { ...config, [key]: !config[key] };
    setConfig(next);
    onUpdateDetectionSettings(currentAccount.id, next);
    setSavedNotice(true);
  };

  const handleSave = () => {
    onUpdateDetectionSettings(currentAccount.id, config);
    setSavedNotice(true);
    onLog('SUCCESS', `🛡️ [@${currentAccount.id}] 『検知・ログアウト対策設定』を保存しました（有効: ${activeCount}/5項目）。`);
  };

  const handleResetDefaults = () => {
    const next = { ...DEFAULT_DETECTION_SETTINGS };
    setConfig(next);
    onUpdateDetectionSettings(currentAccount.id, next);
    setSavedNotice(true);
    onLog('INFO', `🔄 [@${currentAccount.id}] 『検知・ログアウト対策設定』を推奨初期値（全5項目 1=ON）に戻しました。`);
  };

  return (
    <div className="space-y-4 text-xs">
      {/* Header Banner */}
      <div className="bg-zinc-900 border border-indigo-500/30 rounded-xl p-5 shadow-sm">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="space-y-1.5">
            <div className="flex items-center gap-2">
              <div className="p-2 rounded-lg bg-indigo-950/90 border border-indigo-500/40 text-indigo-300">
                <ShieldCheck className="w-5 h-5" />
              </div>
              <div>
                <h2 className="text-sm font-bold text-white flex items-center gap-2">
                  <span>検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）</span>
                  <span className="px-2 py-0.5 rounded bg-indigo-950 text-indigo-200 border border-indigo-500/40 text-[10px]">
                    対象: @{currentAccount.id}
                  </span>
                </h2>
                <p className="text-zinc-400 text-[11px] mt-0.5">
                  Excelシート「<span className="text-indigo-300 font-semibold">検知・ログアウト対策設定</span>」と完全同期。既存のアカウント設定値は上書きせず保持します。
                </p>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <span
              className={`px-2.5 py-1.5 rounded-lg border font-bold text-[11px] ${
                activeCount === 5
                  ? 'bg-emerald-950/70 border-emerald-500/40 text-emerald-300'
                  : 'bg-amber-950/70 border-amber-500/40 text-amber-300'
              }`}
            >
              有効項目: {activeCount} / 5
            </span>
            <button
              onClick={handleResetDefaults}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-zinc-800 hover:bg-zinc-700 text-zinc-200 border border-zinc-700 rounded-lg cursor-pointer transition-colors"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>推奨初期値(全ON)</span>
            </button>
            <button
              onClick={() => onApplyToAllAccounts(config)}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-indigo-950/80 hover:bg-indigo-900 text-indigo-200 border border-indigo-500/40 rounded-lg cursor-pointer transition-colors"
            >
              <Users className="w-3.5 h-3.5" />
              <span>全アカウントへ一括適用</span>
            </button>
            <button
              onClick={handleSave}
              className="flex items-center gap-1.5 px-3.5 py-1.5 bg-indigo-600 hover:bg-indigo-500 text-white font-bold rounded-lg cursor-pointer transition-colors shadow-sm"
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
            <span>@{currentAccount.id} の検知・ログアウト対策設定を反映しました（右上の「.xlsx 出力」またはPythonツールからも編集・保持されます）。</span>
          </div>
        )}
      </div>

      {/* Table matching the Excel layout */}
      <div className="bg-zinc-900 border border-zinc-800 rounded-xl overflow-hidden shadow-sm">
        <div className="bg-indigo-950 px-4 py-2.5 border-b border-indigo-800/70 flex items-center justify-between">
          <span className="font-bold text-white text-xs">
            【検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）】
          </span>
          <span className="text-[11px] text-indigo-200">
            1=ON（有効） / 0=OFF（無効）
          </span>
        </div>

        <div className="divide-y divide-zinc-800">
          {DETECTION_SETTING_DEFS.map((def) => {
            const isOn = config[def.key];
            return (
              <div
                key={def.key}
                className="p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4 hover:bg-zinc-800/30 transition-colors"
              >
                <div className="flex items-start gap-3 lg:w-72 shrink-0">
                  <div className="p-2 rounded-lg bg-indigo-950/80 border border-indigo-500/30 mt-0.5 shrink-0">
                    {KEY_ICONS[def.key]}
                  </div>
                  <div>
                    <div className="font-bold text-indigo-100 text-xs">{def.excelLabel}</div>
                    <div className="text-[11px] text-zinc-400 mt-0.5">{def.shortTitle}</div>
                  </div>
                </div>

                <div className="flex-1 text-[11px] text-zinc-300 leading-relaxed bg-zinc-950/70 border border-zinc-800/80 rounded-lg px-3.5 py-2.5">
                  {def.description}
                </div>

                <div className="flex items-center justify-end gap-2 lg:w-44 shrink-0">
                  <button
                    onClick={() => handleToggle(def.key)}
                    className={`w-full lg:w-36 px-3.5 py-2 rounded-lg font-bold text-xs border transition-all cursor-pointer flex items-center justify-center gap-2 ${
                      isOn
                        ? 'bg-emerald-950/80 hover:bg-emerald-900/80 text-emerald-300 border-emerald-500/50 shadow-sm'
                        : 'bg-rose-950/60 hover:bg-rose-900/60 text-rose-300 border-rose-500/40'
                    }`}
                  >
                    <span
                      className={`w-2 h-2 rounded-full ${isOn ? 'bg-emerald-400' : 'bg-rose-400'}`}
                    />
                    <span>{formatOnOffLabel(isOn)}</span>
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
};
