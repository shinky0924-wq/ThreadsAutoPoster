import React, { useState, useEffect } from 'react';
import { AccountInfo, AiNgWordItem } from '../types';
import {
  DEFAULT_AI_NG_WORDS,
  formatOnOffLabel,
  normalizeAiNgWords,
} from '../utils/spintax';
import {
  ShieldBan,
  Plus,
  Trash2,
  RotateCcw,
  Users,
  FileSpreadsheet,
  CheckCircle2,
  RefreshCw,
} from 'lucide-react';

interface AiNgWordsPageProps {
  currentAccount: AccountInfo;
  onUpdateNgWords: (accountId: string, words: AiNgWordItem[]) => void;
  onApplyToAllAccounts: (words: AiNgWordItem[]) => void;
  onExportAccountExcel: () => void;
  onNavigateToRetrySkip: () => void;
  onLog: (level: 'INFO' | 'SUCCESS' | 'WARN' | 'ERROR', message: string) => void;
}

export const AiNgWordsPage: React.FC<AiNgWordsPageProps> = ({
  currentAccount,
  onUpdateNgWords,
  onApplyToAllAccounts,
  onExportAccountExcel,
  onNavigateToRetrySkip,
  onLog,
}) => {
  const [words, setWords] = useState<AiNgWordItem[]>(() =>
    normalizeAiNgWords(currentAccount.aiNgWords)
  );
  const [newPhrase, setNewPhrase] = useState('');
  const [newMemo, setNewMemo] = useState('');
  const [savedNotice, setSavedNotice] = useState(false);

  useEffect(() => {
    setWords(normalizeAiNgWords(currentAccount.aiNgWords));
    setSavedNotice(false);
  }, [currentAccount.id, currentAccount.aiNgWords]);

  const activeCount = words.filter((w) => w.enabled).length;
  const isNgCheckEnabled = currentAccount.retrySkipSettings?.aiNgCheck !== false;

  const commitWords = (nextList: AiNgWordItem[], msg?: string) => {
    setWords(nextList);
    onUpdateNgWords(currentAccount.id, nextList);
    setSavedNotice(true);
    if (msg) onLog('SUCCESS', msg);
  };

  const handleAddPhrase = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = newPhrase.trim();
    if (!trimmed) return;
    const existsIdx = words.findIndex((w) => w.phrase === trimmed);
    let next: AiNgWordItem[];
    if (existsIdx !== -1) {
      next = words.map((w, i) =>
        i === existsIdx ? { ...w, enabled: true, memo: newMemo.trim() || w.memo } : w
      );
    } else {
      next = [...words, { phrase: trimmed, enabled: true, memo: newMemo.trim() }];
    }
    setNewPhrase('');
    setNewMemo('');
    commitWords(next, `🚫 [@${currentAccount.id}] AI出力NG語句に「${trimmed}」を登録しました。`);
  };

  const handleToggleItem = (idx: number) => {
    const next = words.map((w, i) => (i === idx ? { ...w, enabled: !w.enabled } : w));
    commitWords(next);
  };

  const handleDeleteItem = (idx: number) => {
    const target = words[idx];
    const next = words.filter((_, i) => i !== idx);
    commitWords(next, `🗑️ [@${currentAccount.id}] NG語句「${target.phrase}」を削除しました。`);
  };

  const handleRestoreDefaults = () => {
    const next = DEFAULT_AI_NG_WORDS.map((w) => ({ ...w }));
    commitWords(next, `🔄 [@${currentAccount.id}] AI出力NG語句を標準プリセット11件に戻しました。`);
  };

  return (
    <div className="space-y-4 text-xs">
      {/* Header Card */}
      <div className="bg-zinc-900 border border-rose-500/30 rounded-xl p-5 shadow-sm">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="flex items-start gap-2.5">
            <div className="p-2 rounded-lg bg-rose-950/90 border border-rose-500/40 text-rose-300 mt-0.5">
              <ShieldBan className="w-5 h-5" />
            </div>
            <div>
              <h2 className="text-sm font-bold text-white flex items-center gap-2">
                <span>AI出力NG語句（AI拒否文・警告文ブロックリスト）</span>
                <span className="px-2 py-0.5 rounded bg-rose-950 text-rose-200 border border-rose-500/40 text-[10px]">
                  対象: @{currentAccount.id}
                </span>
              </h2>
              <p className="text-zinc-400 text-[11px] mt-0.5">
                Excelシート「<span className="text-rose-300 font-semibold">AI出力NG語句</span>」と連動。有効(1=ON)の語句がAI生成本文に含まれた場合、そのまま投稿せず再試行またはスキップします。
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <span
              className={`px-2.5 py-1.5 rounded-lg border font-bold text-[11px] ${
                isNgCheckEnabled
                  ? 'bg-emerald-950/70 border-emerald-500/40 text-emerald-300'
                  : 'bg-amber-950/70 border-amber-500/40 text-amber-300'
              }`}
            >
              チェック設定: {isNgCheckEnabled ? '1=ON' : '0=OFF'}（有効 {activeCount}/{words.length}語句）
            </span>
            <button
              onClick={onNavigateToRetrySkip}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-amber-950/70 hover:bg-amber-900/70 text-amber-200 border border-amber-500/40 rounded-lg cursor-pointer transition-colors"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              <span>スキップ・再試行ページへ</span>
            </button>
            <button
              onClick={handleRestoreDefaults}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-zinc-800 hover:bg-zinc-700 text-zinc-200 border border-zinc-700 rounded-lg cursor-pointer transition-colors"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>標準11件を復元</span>
            </button>
            <button
              onClick={() => onApplyToAllAccounts(words)}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-rose-950/80 hover:bg-rose-900 text-rose-200 border border-rose-500/40 rounded-lg cursor-pointer transition-colors"
            >
              <Users className="w-3.5 h-3.5" />
              <span>全アカウントへ一括適用</span>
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
            <span>@{currentAccount.id} のAI出力NG語句リストを更新しました。</span>
          </div>
        )}
      </div>

      {/* Add Form */}
      <form
        onSubmit={handleAddPhrase}
        className="bg-zinc-900 border border-zinc-800 rounded-xl p-4 flex flex-col md:flex-row items-stretch md:items-end gap-3"
      >
        <div className="flex-1">
          <label className="block text-[11px] font-semibold text-zinc-300 mb-1">
            追加するNG語句（部分一致・大文字小文字区別なし）
          </label>
          <input
            type="text"
            value={newPhrase}
            onChange={(e) => setNewPhrase(e.target.value)}
            placeholder="例: 申し訳ありませんが / 倫理ガイドライン"
            className="w-full px-3 py-2 bg-zinc-950 border border-zinc-700 rounded-lg text-white placeholder-zinc-500 focus:outline-none focus:border-rose-500"
          />
        </div>
        <div className="flex-1">
          <label className="block text-[11px] font-semibold text-zinc-300 mb-1">
            メモ・備考（任意）
          </label>
          <input
            type="text"
            value={newMemo}
            onChange={(e) => setNewMemo(e.target.value)}
            placeholder="例: AI作成拒否文の定型フレーズ"
            className="w-full px-3 py-2 bg-zinc-950 border border-zinc-700 rounded-lg text-white placeholder-zinc-500 focus:outline-none focus:border-rose-500"
          />
        </div>
        <button
          type="submit"
          className="px-4 py-2 bg-rose-700 hover:bg-rose-600 text-white font-bold rounded-lg cursor-pointer flex items-center justify-center gap-1.5 shrink-0 transition-colors"
        >
          <Plus className="w-4 h-4" />
          <span>NG語句を追加</span>
        </button>
      </form>

      {/* NG Words Table */}
      <div className="bg-zinc-900 border border-zinc-800 rounded-xl overflow-hidden shadow-sm">
        <div className="overflow-x-auto">
          <table className="w-full text-left">
            <thead className="bg-rose-950 text-rose-100 font-bold border-b border-rose-800/70">
              <tr>
                <th className="py-2.5 px-4">NG語句（AI出力に含まれたらスキップ）</th>
                <th className="py-2.5 px-4 text-center w-36">有効(1=ON/0=OFF)</th>
                <th className="py-2.5 px-4">メモ・備考</th>
                <th className="py-2.5 px-4 text-right w-24">操作</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-zinc-800/70">
              {words.length === 0 ? (
                <tr>
                  <td colSpan={4} className="py-8 text-center text-zinc-500">
                    登録されたNG語句はありません。上のフォームから追加するか「標準11件を復元」を押してください。
                  </td>
                </tr>
              ) : (
                words.map((item, idx) => (
                  <tr
                    key={`${item.phrase}-${idx}`}
                    className={idx % 2 === 1 ? 'bg-rose-950/15 hover:bg-rose-950/25' : 'hover:bg-zinc-800/30'}
                  >
                    <td className="py-2.5 px-4 font-semibold text-white">{item.phrase}</td>
                    <td className="py-2.5 px-4 text-center">
                      <button
                        onClick={() => handleToggleItem(idx)}
                        className={`px-3 py-1 rounded-md font-bold text-[11px] border cursor-pointer transition-colors ${
                          item.enabled
                            ? 'bg-emerald-950/80 text-emerald-300 border-emerald-500/40 hover:bg-emerald-900/80'
                            : 'bg-zinc-950 text-zinc-400 border-zinc-700 hover:bg-zinc-800'
                        }`}
                      >
                        {formatOnOffLabel(item.enabled)}
                      </button>
                    </td>
                    <td className="py-2.5 px-4 text-zinc-300">{item.memo || '—'}</td>
                    <td className="py-2.5 px-4 text-right">
                      <button
                        onClick={() => handleDeleteItem(idx)}
                        className="p-1.5 rounded-lg text-zinc-400 hover:text-rose-300 hover:bg-rose-950/60 cursor-pointer transition-colors"
                        title="このNG語句を削除"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
