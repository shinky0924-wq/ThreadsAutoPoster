import React, { useState } from 'react';
import { 
  Download, 
  FileCode2, 
  FileSpreadsheet, 
  Image as ImageIcon, 
  Check, 
  Copy, 
  ArrowRight, 
  Sparkles,
  HelpCircle,
  FolderOpen,
  CheckCircle2,
  ExternalLink,
  ShieldCheck,
  AlertTriangle
} from 'lucide-react';
import {
  LayoutGrid,
  Settings2,
  Cpu,
  Zap
} from 'lucide-react';
import {
  RAW_THREADS_GUI_APP_PY,
  RAW_THREADS_CLI_PY,
  RAW_CHROME_LAUNCHER_PY,
  RAW_CHROME_LAUNCHER_BAT
} from '../data/rawScript';
import { RAW_PROFILE_LAUNCHER_PY, RAW_PROFILE_EDITOR_PY } from '../data/rawProfileLauncher';
import {
  RAW_MUSE_MONITOR_APP_PY,
  RAW_MUSE_CONFIG_JSON,
  RAW_START_MUSE_MONITOR_BAT,
  RAW_START_MUSE_MONITOR_VBS,
  RAW_REQUIREMENTS_TXT,
  RAW_MUSE_CORE_INIT_PY,
  RAW_MUSE_CORE_CONFIG_LOADER_PY,
  RAW_MUSE_CORE_ACCOUNT_BRIDGE_PY,
  RAW_MUSE_CORE_PROXY_RELAY_PY,
  RAW_MUSE_CORE_AUTO_APPROVE_JS_PY,
  RAW_MUSE_CORE_EXCEL_POST_BRIDGE_PY,
  RAW_MUSE_CORE_AI_POST_GENERATOR_PY,
  RAW_MUSE_CORE_AI_WINDOW_PY,
  RAW_MUSE_CORE_ISOLATED_PANE_WORKER_PY,
  RAW_MUSE_CORE_THREADS_OFFICIAL_API_PY
} from '../data/rawMuseScripts';
import {
  RAW_STANDALONE_APIAI_APP_PY,
  RAW_STANDALONE_APIAI_INIT_PY,
  RAW_STANDALONE_APIAI_THREADS_API_PY,
  RAW_STANDALONE_APIAI_HTTP_AI_PY,
  RAW_STANDALONE_APIAI_WINDOW_BRIDGE_PY,
  RAW_STANDALONE_APIAI_EXCEL_STORE_PY,
  RAW_STANDALONE_APIAI_SCHEDULER_PY,
  RAW_STANDALONE_APIAI_REQ_TXT,
  RAW_STANDALONE_APIAI_SETUP_BAT,
  RAW_STANDALONE_APIAI_START_BAT,
  RAW_STANDALONE_APIAI_START_VBS,
  RAW_STANDALONE_APIAI_README_TXT
} from '../data/rawStandaloneApiAiScripts';
import { AccountInfo } from '../types';
import { exportAccountsConfigWorkbook } from '../utils/excelUtils';
import { createZipBlob, ZipInputFile } from '../utils/zipUtils';
import sampleLanternsUrl from '../assets/images/tobita_street_lanterns_1794644991845.jpg';
import sampleMachiyaUrl from '../assets/images/osaka_machiya_dusk_1794644992304.jpg';

interface DownloadCenterProps {
  accounts?: AccountInfo[];
}

export const DownloadCenter: React.FC<DownloadCenterProps> = ({ accounts = [] }) => {
  const [downloadSuccess, setDownloadSuccess] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);
  const [copiedLauncher, setCopiedLauncher] = useState(false);
  const [showMuseConfigEditor, setShowMuseConfigEditor] = useState(false);
  const [museThreadsUrl, setMuseThreadsUrl] = useState('https://www.threads.net/');
  const [museTargetUrl, setMuseTargetUrl] = useState('https://muse.ai/');
  const [museApproveTexts, setMuseApproveTexts] = useState(
    '許可する, 承認, 承認する, 投稿を承認, Allow, Allow once, Allow & Post, Approve, Approve post, Approve & Post'
  );
  const [museExactSelectors, setMuseExactSelectors] = useState('');
  const [museRequiredClasses, setMuseRequiredClasses] = useState('');
  const [museDispatchPrompt, setMuseDispatchPrompt] = useState(
    '以下の文章を一切改変せず、そのままThreadsに投稿してください。\n\n{text}'
  );
  const [museIntervalMin, setMuseIntervalMin] = useState(60);
  const [museIntervalMax, setMuseIntervalMax] = useState(180);
  const [museNewChatEveryN, setMuseNewChatEveryN] = useState(1);

  const buildCustomMuseConfigJson = (): string => {
    try {
      const base = JSON.parse(RAW_MUSE_CONFIG_JSON);
      base.urls.threads_url = museThreadsUrl.trim() || 'https://www.threads.net/';
      base.urls.muse_url = museTargetUrl.trim() || 'https://muse.ai/';
      const parsedTexts = museApproveTexts
        .split(/[,、\n]/)
        .map((s) => s.trim())
        .filter(Boolean);
      if (parsedTexts.length > 0) {
        base.auto_approve.match_texts = parsedTexts;
      }
      base.auto_approve.exact_css_selectors = museExactSelectors
        .split(/[\n,]/)
        .map((s) => s.trim())
        .filter(Boolean);
      base.auto_approve.required_class_keywords = museRequiredClasses
        .split(/[\n,]/)
        .map((s) => s.trim())
        .filter(Boolean);
      if (base.dispatch) {
        base.dispatch.prompt_template =
          museDispatchPrompt.trim() ||
          '以下の文章を一切改変せず、そのままThreadsに投稿してください。\n\n{text}';
        const minM = Math.max(1, Number(museIntervalMin) || 60);
        const maxM = Math.max(minM, Number(museIntervalMax) || 180);
        base.dispatch.interval_min_minutes = minM;
        base.dispatch.interval_max_minutes = maxM;
        base.dispatch.new_chat_every_n_posts = Math.max(0, Number(museNewChatEveryN) || 0);
        base.dispatch.new_chat_url = base.urls.muse_url;
      }
      return JSON.stringify(base, null, 2);
    } catch {
      return RAW_MUSE_CONFIG_JSON;
    }
  };

  const getMuseSuiteZipFiles = (): ZipInputFile[] => [
    { name: 'muse_monitor_app.py', content: RAW_MUSE_MONITOR_APP_PY },
    { name: 'muse_config.json', content: buildCustomMuseConfigJson() },
    { name: 'start_muse_monitor.vbs', content: RAW_START_MUSE_MONITOR_VBS },
    { name: 'start_muse_monitor.bat', content: RAW_START_MUSE_MONITOR_BAT },
    { name: 'requirements.txt', content: RAW_REQUIREMENTS_TXT },
    { name: 'muse_core/__init__.py', content: RAW_MUSE_CORE_INIT_PY },
    { name: 'muse_core/config_loader.py', content: RAW_MUSE_CORE_CONFIG_LOADER_PY },
    { name: 'muse_core/account_bridge.py', content: RAW_MUSE_CORE_ACCOUNT_BRIDGE_PY },
    { name: 'muse_core/proxy_relay.py', content: RAW_MUSE_CORE_PROXY_RELAY_PY },
    { name: 'muse_core/auto_approve_js.py', content: RAW_MUSE_CORE_AUTO_APPROVE_JS_PY },
    { name: 'muse_core/excel_post_bridge.py', content: RAW_MUSE_CORE_EXCEL_POST_BRIDGE_PY },
    { name: 'muse_core/ai_post_generator.py', content: RAW_MUSE_CORE_AI_POST_GENERATOR_PY },
    { name: 'muse_core/ai_window.py', content: RAW_MUSE_CORE_AI_WINDOW_PY },
    { name: 'muse_core/isolated_pane_worker.py', content: RAW_MUSE_CORE_ISOLATED_PANE_WORKER_PY },
    { name: 'muse_core/threads_official_api.py', content: RAW_MUSE_CORE_THREADS_OFFICIAL_API_PY },
  ];

  const downloadMuseSuiteZipDirectly = () => {
    try {
      const zipBlob = createZipBlob(getMuseSuiteZipFiles());
      triggerBlobDownload(
        zipBlob,
        'ThreadsAutoPoster_MuseMonitor_Suite.zip',
        'ThreadsAutoPoster_MuseMonitor_Suite.zip (PySide6マルチプロセス分離＋muse_config.json一式) をダウンロードしました！'
      );
    } catch (err: any) {
      console.error(err);
    }
  };

  // Instant 100% clean Blob download for threads_gui_app.py
  const downloadPythonDirectly = () => {
    try {
      const blob = new Blob([RAW_THREADS_GUI_APP_PY], { type: 'text/x-python;charset=utf-8' });
      const blobUrl = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = blobUrl;
      a.download = 'threads_gui_app.py';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(blobUrl);
      setDownloadSuccess('threads_gui_app.py (最新版) のダウンロードを開始しました！');
      setTimeout(() => setDownloadSuccess(null), 4000);
    } catch (err: any) {
      console.error(err);
    }
  };

  // Instant 100% clean Blob download for profile_launcher.py
  const downloadProfileLauncherDirectly = () => {
    try {
      const blob = new Blob([RAW_PROFILE_LAUNCHER_PY], { type: 'text/x-python;charset=utf-8' });
      const blobUrl = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = blobUrl;
      a.download = 'profile_launcher.py';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(blobUrl);
      setDownloadSuccess('profile_launcher.py (ログイン・プロファイル生成ツール) のダウンロードを開始しました！');
      setTimeout(() => setDownloadSuccess(null), 4000);
    } catch (err: any) {
      console.error(err);
    }
  };

  const triggerBlobDownload = (blob: Blob, filename: string, msg: string) => {
    const blobUrl = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = blobUrl;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(blobUrl);
    setDownloadSuccess(msg);
    setTimeout(() => setDownloadSuccess(null), 5000);
  };

  const downloadChromeLauncherDirectly = () => {
    try {
      const blob = new Blob([RAW_CHROME_LAUNCHER_PY], { type: 'text/x-python;charset=utf-8' });
      triggerBlobDownload(blob, 'chrome_launcher.py', 'chrome_launcher.py (完全手動Chromeプロファイル起動ツール) のダウンロードを開始しました！');
    } catch (err: any) {
      console.error(err);
    }
  };

  const downloadTextFileBlob = (content: string, filename: string, label: string) => {
    try {
      const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
      triggerBlobDownload(blob, filename, `${label} (${filename}) のダウンロードを開始しました！`);
    } catch (err: any) {
      console.error(err);
    }
  };

  const isPkZipBytes = (bytes: Uint8Array): boolean =>
    bytes.length >= 22 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04;

  const isPeExeBytes = (bytes: Uint8Array): boolean =>
    bytes.length >= 64 && bytes[0] === 0x4d && bytes[1] === 0x5a;

  const isJpegBytes = (bytes: Uint8Array): boolean =>
    bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8;

  const buildAllInOneBrowserZipFiles = async (): Promise<ZipInputFile[]> => {
    const startGuiBat = [
      '@echo off',
      'chcp 65001 >nul 2>&1',
      'cd /d "%~dp0"',
      'python threads_gui_app.py',
      'if errorlevel 1 pause',
    ].join('\r\n');

    const setupPythonBat = [
      '@echo off',
      'chcp 65001 >nul 2>&1',
      'cd /d "%~dp0"',
      'python -m pip install --upgrade pip',
      'python -m pip install -r requirements.txt',
      'python -m playwright install chromium',
      'echo Setup complete!',
      'pause',
    ].join('\r\n');

    const baseFiles: ZipInputFile[] = [
      { name: 'threads_gui_app.py', content: RAW_THREADS_GUI_APP_PY },
      { name: 'threads_auto_poster_cli.py', content: RAW_THREADS_CLI_PY },
      { name: 'profile_launcher.py', content: RAW_PROFILE_LAUNCHER_PY },
      { name: 'profile_editor.py', content: RAW_PROFILE_EDITOR_PY },
      { name: 'chrome_launcher.py', content: RAW_CHROME_LAUNCHER_PY },
      { name: 'chrome_launcher.bat', content: RAW_CHROME_LAUNCHER_BAT },
      { name: 'start_gui.bat', content: startGuiBat },
      { name: '0_Python環境セットアップ.bat', content: setupPythonBat },
      ...getMuseSuiteZipFiles(),
    ];

    try {
      const [rExe, rAcc, r1, r2] = await Promise.all([
        fetch('/download/ThreadsAutoPoster.exe', { credentials: 'same-origin' }),
        fetch('/data/アカウント情報.xlsx', { credentials: 'same-origin' }),
        fetch(sampleMachiyaUrl),
        fetch(sampleLanternsUrl),
      ]);
      if (rExe.ok) {
        const exeBytes = new Uint8Array(await rExe.arrayBuffer());
        if (isPeExeBytes(exeBytes)) {
          baseFiles.push({ name: 'ThreadsAutoPoster.exe', content: exeBytes });
        }
      }
      if (rAcc.ok) {
        const accBytes = new Uint8Array(await rAcc.arrayBuffer());
        if (isPkZipBytes(accBytes)) {
          baseFiles.push({ name: 'アカウント情報.xlsx', content: accBytes });
        }
      }
      if (r1.ok) {
        const b1 = new Uint8Array(await r1.arrayBuffer());
        if (isJpegBytes(b1)) {
          baseFiles.push({ name: 'images/backgrounds/osaka_machiya_dusk.jpg', content: b1 });
        }
      }
      if (r2.ok) {
        const b2 = new Uint8Array(await r2.arrayBuffer());
        if (isJpegBytes(b2)) {
          baseFiles.push({ name: 'images/backgrounds/tobita_street_lanterns.jpg', content: b2 });
        }
      }
    } catch {
      // Optional binary/asset fetch
    }

    return baseFiles.map((f) => ({ name: `ThreadsAutoPoster/${f.name}`, content: f.content }));
  };

  const downloadAllInOnePackageZip = async (filename = 'ThreadsAutoPoster_AllInOne_Package.zip') => {
    try {
      // 1. Try fetching the prebuilt ZIP with credentials and verify PKZIP magic header (PK\x03\x04)
      try {
        const res = await fetch('/download/ThreadsAutoPoster_Windows_Package.zip', {
          credentials: 'same-origin',
          cache: 'no-store',
        });
        if (res.ok) {
          const bytes = new Uint8Array(await res.arrayBuffer());
          if (isPkZipBytes(bytes) && bytes.length > 100000) {
            triggerBlobDownload(
              new Blob([bytes], { type: 'application/zip' }),
              filename,
              `${filename}（元ツール＋Muse＋APIAI 全部入りフルパッケージ）をダウンロードしました！`
            );
            return;
          }
        }
      } catch {
        // Fallback to pure in-browser PKZIP generation below
      }

      // 2. Pure in-browser PKZIP fallback (100% immune to iframe proxy/auth redirects)
      const files = await buildAllInOneBrowserZipFiles();
      const zipBlob = createZipBlob(files);
      triggerBlobDownload(
        zipBlob,
        filename,
        `${filename}（ブラウザ直接生成・元ツール＋Muse＋APIAI 全部入り）をダウンロードしました！`
      );
    } catch (err: any) {
      console.error(err);
    }
  };

  const downloadStandaloneApiAiZip = async () => {
    const filename = 'ThreadsAPIAI_Standalone.zip';
    try {
      try {
        const res = await fetch('/download/ThreadsAPIAI_Standalone.zip', {
          credentials: 'same-origin',
          cache: 'no-store',
        });
        if (res.ok) {
          const bytes = new Uint8Array(await res.arrayBuffer());
          if (isPkZipBytes(bytes) && bytes.length > 5000) {
            triggerBlobDownload(
              new Blob([bytes], { type: 'application/zip' }),
              filename,
              `${filename}（超軽量・ブラウザ不要・APIAI専用Windows独立版）をダウンロードしました！`
            );
            return;
          }
        }
      } catch {
        // Fallback to in-browser PKZIP generation
      }

      const files: ZipInputFile[] = [
        { name: 'ThreadsAPIAI/threads_apiai_app.py', content: RAW_STANDALONE_APIAI_APP_PY },
        { name: 'ThreadsAPIAI/apiai_core/__init__.py', content: RAW_STANDALONE_APIAI_INIT_PY },
        { name: 'ThreadsAPIAI/apiai_core/threads_api.py', content: RAW_STANDALONE_APIAI_THREADS_API_PY },
        { name: 'ThreadsAPIAI/apiai_core/http_ai_generator.py', content: RAW_STANDALONE_APIAI_HTTP_AI_PY },
        { name: 'ThreadsAPIAI/apiai_core/ai_window_bridge.py', content: RAW_STANDALONE_APIAI_WINDOW_BRIDGE_PY },
        { name: 'ThreadsAPIAI/apiai_core/excel_store.py', content: RAW_STANDALONE_APIAI_EXCEL_STORE_PY },
        { name: 'ThreadsAPIAI/apiai_core/scheduler_engine.py', content: RAW_STANDALONE_APIAI_SCHEDULER_PY },
        { name: 'ThreadsAPIAI/requirements.txt', content: RAW_STANDALONE_APIAI_REQ_TXT },
        { name: 'ThreadsAPIAI/0_セットアップ.bat', content: RAW_STANDALONE_APIAI_SETUP_BAT },
        { name: 'ThreadsAPIAI/start_apiai.bat', content: RAW_STANDALONE_APIAI_START_BAT },
        { name: 'ThreadsAPIAI/start_apiai.vbs', content: RAW_STANDALONE_APIAI_START_VBS },
        { name: 'ThreadsAPIAI/README_使い方.txt', content: RAW_STANDALONE_APIAI_README_TXT },
      ];
      const zipBlob = createZipBlob(files);
      triggerBlobDownload(
        zipBlob,
        filename,
        `${filename}（超軽量・ブラウザ不要・APIAI専用Windows独立版）をダウンロードしました！`
      );
    } catch (err: any) {
      console.error(err);
    }
  };

  const downloadUpdateOnlyZipDirectly = async () => {
    try {
      const files: ZipInputFile[] = [
        { name: 'threads_gui_app.py', content: RAW_THREADS_GUI_APP_PY },
        { name: 'threads_auto_poster_cli.py', content: RAW_THREADS_CLI_PY },
        { name: 'profile_launcher.py', content: RAW_PROFILE_LAUNCHER_PY },
        { name: 'profile_editor.py', content: RAW_PROFILE_EDITOR_PY },
        { name: 'chrome_launcher.py', content: RAW_CHROME_LAUNCHER_PY },
        { name: 'chrome_launcher.bat', content: RAW_CHROME_LAUNCHER_BAT },
        ...getMuseSuiteZipFiles(),
      ];
      try {
        const [rExe, r1, r2] = await Promise.all([
          fetch('/download/ThreadsAutoPoster.exe', { credentials: 'same-origin' }),
          fetch(sampleMachiyaUrl),
          fetch(sampleLanternsUrl)
        ]);
        if (rExe.ok) {
          const exeBytes = new Uint8Array(await rExe.arrayBuffer());
          if (isPeExeBytes(exeBytes)) {
            files.push({ name: 'ThreadsAutoPoster.exe', content: exeBytes });
          }
        }
        if (r1.ok) {
          const b1 = new Uint8Array(await r1.arrayBuffer());
          if (isJpegBytes(b1)) {
            files.push({ name: 'images/backgrounds/osaka_machiya_dusk.jpg', content: b1 });
          }
        }
        if (r2.ok) {
          const b2 = new Uint8Array(await r2.arrayBuffer());
          if (isJpegBytes(b2)) {
            files.push({ name: 'images/backgrounds/tobita_street_lanterns.jpg', content: b2 });
          }
        }
      } catch {
        // Optional binary/asset fetch
      }
      const zipBlob = createZipBlob(files);
      triggerBlobDownload(
        zipBlob,
        'ThreadsAutoPoster_update_only.zip',
        'ThreadsAutoPoster_update_only.zip (元ツール＋Muse＋APIAI 最新版・Excel保護版) をダウンロードしました！'
      );
    } catch (err: any) {
      console.error(err);
    }
  };

  const copyScriptToClipboard = () => {
    navigator.clipboard.writeText(RAW_THREADS_GUI_APP_PY);
    setCopied(true);
    setTimeout(() => setCopied(false), 3000);
  };

  const copyLauncherToClipboard = () => {
    navigator.clipboard.writeText(RAW_PROFILE_LAUNCHER_PY);
    setCopiedLauncher(true);
    setTimeout(() => setCopiedLauncher(false), 3000);
  };

  const downloadExcelFile = (url: string, filename: string) => {
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  };

  const downloadAccountsExcelDirectly = async () => {
    try {
      if (accounts && accounts.length > 0) {
        await exportAccountsConfigWorkbook(accounts);
      } else {
        downloadExcelFile('/data/アカウント情報.xlsx', 'アカウント情報.xlsx');
      }
      setDownloadSuccess('アカウント情報.xlsx (カラー書式・sessionid・プロファイル連携版) のダウンロードを開始しました！');
      setTimeout(() => setDownloadSuccess(null), 4000);
    } catch (err: any) {
      console.error(err);
      downloadExcelFile('/data/アカウント情報.xlsx', 'アカウント情報.xlsx');
    }
  };

  return (
    <div className="bg-zinc-900 border border-zinc-800 rounded-xl p-5 space-y-6 shadow-sm text-xs">
      {/* Header Banner */}
      <div className="pb-4 border-b border-zinc-800 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2">
          <div className="p-2 rounded-xl bg-indigo-950 text-indigo-400 border border-indigo-800">
            <FolderOpen className="w-5 h-5" />
          </div>
          <div>
            <h3 className="text-sm font-bold text-white flex items-center gap-2">
              Windows既存フォルダ更新用ファイル (threads_gui_app.py & エクセル)
            </h3>
            <p className="text-zinc-400 text-xs mt-0.5">
              この画面から最新の <span className="font-mono text-indigo-300 font-bold">threads_gui_app.py</span> を直接ダウンロードできます
            </p>
          </div>
        </div>
      </div>

      {downloadSuccess && (
        <div className="p-3.5 rounded-xl bg-emerald-950/80 border border-emerald-800 text-emerald-300 flex items-center gap-2 font-medium">
          <CheckCircle2 className="w-5 h-5 text-emerald-400 shrink-0" />
          <span>{downloadSuccess}</span>
        </div>
      )}

      {/* ⚡ Standalone Ultra-Lightweight Threads APIAI App Card (Zero Browser / Separate ZIP) */}
      <div className="p-5 rounded-2xl bg-gradient-to-br from-cyan-950/75 via-sky-950/60 to-zinc-950 border-2 border-cyan-500/80 shadow-2xl space-y-3.5">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div className="space-y-1 flex-1 min-w-[260px]">
            <div className="flex items-center gap-2">
              <span className="p-2 rounded-lg bg-cyan-600 text-white shadow-lg">
                <Zap className="w-5 h-5" />
              </span>
              <div>
                <h4 className="text-base font-bold text-white flex items-center gap-2 flex-wrap">
                  Threads APIAI 専用アプリ（超軽量・Windows独立版 ZIP）
                  <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-cyan-950 text-cyan-300 border border-cyan-700 font-mono">
                    Muse・Chrome・Playwright不要 / 50KB台
                  </span>
                </h4>
                <p className="text-zinc-300 text-xs mt-0.5 leading-relaxed">
                  Threads公式APIとAI生成APIだけで完結する<strong className="text-cyan-200">完全独立アプリ</strong>です。重いブラウザやPySide6を一切使わず、<code className="text-white font-mono">0_セットアップ.bat</code>（openpyxl 1個のみ）→ <code className="text-cyan-200 font-mono">start_apiai.vbs</code> で即起動。トークン接続確認・60日長期変換＆更新・今すぐ1件テスト投稿・複数アカウント自動投稿・自動削除を1画面で管理できます。既存のアカウントExcelもそのままフォルダ指定で読み込み可能です。
                </p>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={() => void downloadStandaloneApiAiZip()}
              className="flex items-center gap-2 px-4 py-2.5 bg-gradient-to-r from-cyan-600 to-teal-600 hover:from-cyan-500 hover:to-teal-500 text-white font-bold rounded-xl shadow-lg text-xs cursor-pointer transition-all active:scale-95"
            >
              <Download className="w-4 h-4" />
              <span>⚡ ThreadsAPIAI_Standalone.zip をダウンロード</span>
            </button>
          </div>
        </div>
      </div>

      {/* 🌟 All-in-One Combined ZIP Card (Original ThreadsAutoPoster + Muse Monitor + APIAI) */}
      <div className="p-5 rounded-2xl bg-gradient-to-br from-emerald-950/75 via-teal-950/60 to-zinc-950 border-2 border-emerald-500/80 shadow-2xl space-y-3.5">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div className="space-y-1">
            <div className="flex items-center gap-2">
              <span className="p-2 rounded-lg bg-emerald-600 text-white shadow-lg">
                <Sparkles className="w-5 h-5" />
              </span>
              <div>
                <h4 className="text-base font-bold text-white flex items-center gap-2 flex-wrap">
                  統合オールインワン ZIP（元 ThreadsAutoPoster ＋ Muse監視 ＋ APIAI公式API 全部入り）
                  <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-emerald-950 text-emerald-300 border border-emerald-700 font-mono">
                    1フォルダ完結・最新版
                  </span>
                </h4>
                <p className="text-zinc-300 text-xs mt-0.5">
                  元の自動投稿ツール（<code className="text-white font-mono">ThreadsAutoPoster.exe</code> / <code className="text-white font-mono">threads_gui_app.py</code>）と Muse・APIAI監視ツール（<code className="text-emerald-200 font-mono">start_muse_monitor.vbs</code> / <code className="text-emerald-200 font-mono">muse_core/</code>）を1つのZIPに完全合体済み。解凍後、同じ <code className="text-white font-mono">アカウント情報.xlsx</code> と各アカウントExcelを共有して両方すぐ起動できます。
                </p>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={() => void downloadAllInOnePackageZip('ThreadsAutoPoster_AllInOne_Package.zip')}
              className="flex items-center gap-2 px-4 py-2.5 bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 text-white font-bold rounded-xl shadow-lg text-xs cursor-pointer transition-all active:scale-95"
            >
              <Download className="w-4 h-4" />
              <span>📦 統合フルパッケージ ZIP（新規導入・全部入り）</span>
            </button>

            <button
              onClick={downloadUpdateOnlyZipDirectly}
              className="flex items-center gap-2 px-4 py-2.5 bg-zinc-800 hover:bg-zinc-700 text-emerald-300 font-bold rounded-xl border border-emerald-700/70 text-xs cursor-pointer transition-all active:scale-95"
            >
              <Download className="w-4 h-4" />
              <span>🔄 統合上書きアップデート ZIP（既存Excel保護）</span>
            </button>
          </div>
        </div>
      </div>

      {/* 🧩 NEW Feature Card: Muse Multi-Pane Auto-Approve Monitor (PySide6 + Multi-Process Isolation) */}
      <div className="p-5 rounded-2xl bg-gradient-to-br from-fuchsia-950/70 via-indigo-950/60 to-zinc-950 border-2 border-fuchsia-500/80 shadow-2xl space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div className="space-y-1.5">
            <div className="flex items-center gap-2">
              <span className="p-2 rounded-lg bg-fuchsia-600 text-white shadow-lg">
                <LayoutGrid className="w-6 h-6" />
              </span>
              <div>
                <h4 className="text-base font-bold text-white flex items-center gap-2 flex-wrap">
                  Muse マルチアカウント自動承認モニター (PySide6 + 完全マルチプロセス分離)
                  <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-fuchsia-950 text-fuchsia-300 border border-fuchsia-700 font-mono">
                    ペイン別プロキシ・完全分離
                  </span>
                </h4>
                <p className="text-zinc-300 text-xs mt-0.5">
                  アカウントごとに <code className="text-fuchsia-200 font-mono">isolated_pane_worker.py</code> を別プロセス起動し、認証付きプロキシ・Cookie・LocalStorage・UAを100%独立。左ペイン(Threads直操作)と右ペイン(Muse自動承認)を同時監視します。
                </p>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={downloadMuseSuiteZipDirectly}
              className="flex items-center gap-2 px-4 py-2.5 bg-gradient-to-r from-fuchsia-600 to-indigo-600 hover:from-fuchsia-500 hover:to-indigo-500 text-white font-bold rounded-xl shadow-lg text-xs cursor-pointer transition-all active:scale-95"
            >
              <Download className="w-4 h-4" />
              <span>📦 Museモニター一式 ZIP</span>
            </button>

            <button
              onClick={() => downloadTextFileBlob(buildCustomMuseConfigJson(), 'muse_config.json', 'Muse外部設定JSON')}
              className="flex items-center gap-1.5 px-3.5 py-2.5 bg-zinc-800 hover:bg-zinc-700 text-fuchsia-300 font-bold rounded-xl border border-fuchsia-700/70 text-xs cursor-pointer transition-all"
            >
              <Download className="w-4 h-4" />
              <span>muse_config.json</span>
            </button>

            <button
              onClick={() => downloadTextFileBlob(RAW_MUSE_MONITOR_APP_PY, 'muse_monitor_app.py', 'Muse監視親アプリ')}
              className="flex items-center gap-1.5 px-3 py-2.5 bg-zinc-800 hover:bg-zinc-700 text-zinc-200 font-medium rounded-xl border border-zinc-700 text-xs cursor-pointer transition-all"
            >
              <Download className="w-4 h-4" />
              <span>muse_monitor_app.py</span>
            </button>

            <button
              onClick={() => downloadTextFileBlob(RAW_START_MUSE_MONITOR_VBS, 'start_muse_monitor.vbs', 'Muse起動ランチャー(CMDなし)')}
              className="flex items-center gap-1.5 px-3 py-2.5 bg-zinc-800 hover:bg-zinc-700 text-emerald-300 font-bold rounded-xl border border-emerald-700/70 text-xs cursor-pointer transition-all"
            >
              <Download className="w-4 h-4" />
              <span>start_muse_monitor.vbs (CMDなし)</span>
            </button>

            <button
              onClick={() => downloadTextFileBlob(RAW_START_MUSE_MONITOR_BAT, 'start_muse_monitor.bat', 'Muse起動バッチ')}
              className="flex items-center gap-1.5 px-3 py-2.5 bg-zinc-800 hover:bg-zinc-700 text-zinc-200 font-medium rounded-xl border border-zinc-700 text-xs cursor-pointer transition-all"
            >
              <Download className="w-4 h-4" />
              <span>start_muse_monitor.bat</span>
            </button>

            <button
              onClick={() => setShowMuseConfigEditor((v) => !v)}
              className="flex items-center gap-1.5 px-3 py-2.5 bg-indigo-950/90 hover:bg-indigo-900 text-indigo-200 font-bold rounded-xl border border-indigo-700/80 text-xs cursor-pointer transition-all"
            >
              <Settings2 className="w-4 h-4" />
              <span>{showMuseConfigEditor ? '設定カスタムを閉じる' : 'URL・承認ボタン設定カスタム'}</span>
            </button>
          </div>
        </div>

        {/* Highlights */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-2.5">
          <div className="p-2.5 rounded-lg bg-zinc-900/90 border border-zinc-800 text-zinc-300">
            <div className="font-bold text-fuchsia-300 mb-0.5 flex items-center gap-1.5">
              <Cpu className="w-3.5 h-3.5" />
              <span>① アカウント別プロセス＋認証プロキシ分離</span>
            </div>
            <div className="text-[11px] text-zinc-400">
              <code className="text-white">proxy_relay.py</code> がアカウント毎に専用ローカル中継ポートを割り当て、認証ダイアログなしで HTTP/HTTPS/SOCKS5 プロキシを完全独立適用。
            </div>
          </div>
          <div className="p-2.5 rounded-lg bg-zinc-900/90 border border-zinc-800 text-zinc-300">
            <div className="font-bold text-sky-300 mb-0.5">② 左:Threads直操作 / 右:Muse監視</div>
            <div className="text-[11px] text-zinc-400">
              同一 <code className="text-white">qt_profiles/&lt;ID&gt;</code> と同一プロキシ内でThreads直操作とMuse自動承認を2分割表示。同時ログイン弾き＆セッション乖離を防止。
            </div>
          </div>
          <div className="p-2.5 rounded-lg bg-zinc-900/90 border border-zinc-800 text-zinc-300">
            <div className="font-bold text-emerald-300 mb-0.5">③ 方法B: 固定ポスト＆AIポスト両対応</div>
            <div className="text-[11px] text-zinc-400">
              既存の <code className="text-white">&lt;アカウントID&gt;.xlsx</code> の「基本」だけでなく「AIポスト」シートにも完全対応。PC側AI生成→極短送信→承認後に履歴へ自動記録。
            </div>
          </div>
        </div>

        {/* Optional inline config customizer before download */}
        {showMuseConfigEditor && (
          <div className="p-4 rounded-xl bg-zinc-950/90 border border-fuchsia-800/70 space-y-3">
            <div className="text-xs font-bold text-fuchsia-300">
              ⚙️ ダウンロード用 muse_config.json カスタマイズ（ここに入力した内容がZIP・JSONダウンロードにそのまま反映されます）
            </div>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              <label className="space-y-1 block">
                <span className="text-[11px] text-zinc-400">左ペイン URL (Threads直操作)</span>
                <input
                  type="text"
                  value={museThreadsUrl}
                  onChange={(e) => setMuseThreadsUrl(e.target.value)}
                  className="w-full px-2.5 py-1.5 rounded-lg bg-zinc-900 border border-zinc-700 text-white font-mono text-xs focus:outline-none focus:border-fuchsia-500"
                />
              </label>
              <label className="space-y-1 block">
                <span className="text-[11px] text-zinc-400">右ペイン URL (Muse 承認画面)</span>
                <input
                  type="text"
                  value={museTargetUrl}
                  onChange={(e) => setMuseTargetUrl(e.target.value)}
                  className="w-full px-2.5 py-1.5 rounded-lg bg-zinc-900 border border-zinc-700 text-white font-mono text-xs focus:outline-none focus:border-fuchsia-500"
                />
              </label>
              <label className="space-y-1 block md:col-span-2">
                <span className="text-[11px] text-zinc-400">自動承認ボタン一致テキスト（カンマ区切り）</span>
                <input
                  type="text"
                  value={museApproveTexts}
                  onChange={(e) => setMuseApproveTexts(e.target.value)}
                  className="w-full px-2.5 py-1.5 rounded-lg bg-zinc-900 border border-zinc-700 text-white font-mono text-xs focus:outline-none focus:border-fuchsia-500"
                />
              </label>
              <label className="space-y-1 block">
                <span className="text-[11px] text-zinc-400">厳密CSSセレクタ（任意・カンマ区切り、例: button.muse-approve）</span>
                <input
                  type="text"
                  value={museExactSelectors}
                  onChange={(e) => setMuseExactSelectors(e.target.value)}
                  placeholder="未指定時はテキスト一致で探索"
                  className="w-full px-2.5 py-1.5 rounded-lg bg-zinc-900 border border-zinc-700 text-white font-mono text-xs focus:outline-none focus:border-fuchsia-500"
                />
              </label>
              <label className="space-y-1 block">
                <span className="text-[11px] text-zinc-400">必須クラス名キーワード（任意・カンマ区切り）</span>
                <input
                  type="text"
                  value={museRequiredClasses}
                  onChange={(e) => setMuseRequiredClasses(e.target.value)}
                  placeholder="例: primary, approve"
                  className="w-full px-2.5 py-1.5 rounded-lg bg-zinc-900 border border-zinc-700 text-white font-mono text-xs focus:outline-none focus:border-fuchsia-500"
                />
              </label>
              <label className="space-y-1 block md:col-span-2">
                <span className="text-[11px] text-zinc-400">方法B 省トークン送信プロンプト（&#123;text&#125; がExcel投稿文に置換）</span>
                <textarea
                  rows={2}
                  value={museDispatchPrompt}
                  onChange={(e) => setMuseDispatchPrompt(e.target.value)}
                  className="w-full px-2.5 py-1.5 rounded-lg bg-zinc-900 border border-zinc-700 text-white font-mono text-xs focus:outline-none focus:border-fuchsia-500"
                />
              </label>
              <div className="grid grid-cols-3 gap-2 md:col-span-2">
                <label className="space-y-1 block">
                  <span className="text-[11px] text-zinc-400">送信間隔 最小(分)</span>
                  <input
                    type="number"
                    min={1}
                    value={museIntervalMin}
                    onChange={(e) => setMuseIntervalMin(Number(e.target.value))}
                    className="w-full px-2.5 py-1.5 rounded-lg bg-zinc-900 border border-zinc-700 text-white font-mono text-xs focus:outline-none focus:border-fuchsia-500"
                  />
                </label>
                <label className="space-y-1 block">
                  <span className="text-[11px] text-zinc-400">送信間隔 最大(分)</span>
                  <input
                    type="number"
                    min={1}
                    value={museIntervalMax}
                    onChange={(e) => setMuseIntervalMax(Number(e.target.value))}
                    className="w-full px-2.5 py-1.5 rounded-lg bg-zinc-900 border border-zinc-700 text-white font-mono text-xs focus:outline-none focus:border-fuchsia-500"
                  />
                </label>
                <label className="space-y-1 block">
                  <span className="text-[11px] text-zinc-400">新規チャット切替(件ごと / 0で無効)</span>
                  <input
                    type="number"
                    min={0}
                    value={museNewChatEveryN}
                    onChange={(e) => setMuseNewChatEveryN(Number(e.target.value))}
                    className="w-full px-2.5 py-1.5 rounded-lg bg-zinc-900 border border-zinc-700 text-white font-mono text-xs focus:outline-none focus:border-fuchsia-500"
                  />
                </label>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* 🛠️ Chrome Custom Profile Launcher Card */}
      <div className="p-5 rounded-2xl bg-gradient-to-br from-teal-950/70 via-zinc-950 to-zinc-950 border-2 border-teal-500/80 shadow-2xl space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div className="space-y-1.5">
            <div className="flex items-center gap-2">
              <span className="p-2 rounded-lg bg-teal-600 text-white shadow-lg">
                <FolderOpen className="w-6 h-6" />
              </span>
              <div>
                <h4 className="text-base font-bold text-white flex items-center gap-2">
                  chrome_launcher (完全手動プロファイル起動ツール)
                  <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-teal-950 text-teal-300 border border-teal-700 font-mono">
                    初回手動・2回目以降自動
                  </span>
                </h4>
                <p className="text-zinc-300 text-xs">
                  プロファイル名（例: <code className="text-white font-mono">wqwq1320</code>）を入力するだけで純正Chromeを起動。勝手なURL遷移なしで手動ログインし、2回目以降はそのまま自動運用できます。
                </p>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={() => void downloadAllInOnePackageZip('ThreadsAutoPoster_Windows_Package.zip')}
              className="flex items-center gap-2 px-4 py-2.5 bg-gradient-to-r from-indigo-600 to-sky-600 hover:from-indigo-500 hover:to-sky-500 text-white font-bold rounded-xl shadow-lg text-xs cursor-pointer transition-all active:scale-95"
            >
              <Download className="w-4 h-4" />
              <span>📦 Windows版 フルパッケージ一式 ZIP</span>
            </button>

            <button
              onClick={downloadUpdateOnlyZipDirectly}
              className="flex items-center gap-2 px-4 py-2.5 bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 text-white font-bold rounded-xl shadow-lg text-xs cursor-pointer transition-all active:scale-95"
            >
              <Download className="w-4 h-4" />
              <span>🔄 更新用ファイルのみ ZIP（ブラウザ直接生成・Excel保護）</span>
            </button>

            <a
              href="/download/ThreadsAutoPoster.exe"
              download="ThreadsAutoPoster.exe"
              className="flex items-center gap-2 px-3.5 py-2.5 bg-amber-600 hover:bg-amber-500 text-white font-bold rounded-xl shadow text-xs cursor-pointer transition-all"
            >
              <Download className="w-4 h-4" />
              <span>ThreadsAutoPoster.exe</span>
            </a>

            <button
              onClick={downloadPythonDirectly}
              className="flex items-center gap-2 px-3.5 py-2.5 bg-zinc-800 hover:bg-zinc-700 text-emerald-300 font-bold rounded-xl border border-emerald-700/70 text-xs cursor-pointer transition-all"
            >
              <Download className="w-4 h-4" />
              <span>threads_gui_app.py</span>
            </button>

            <button
              onClick={downloadChromeLauncherDirectly}
              className="flex items-center gap-2 px-3.5 py-2.5 bg-zinc-800 hover:bg-zinc-700 text-teal-300 font-bold rounded-xl border border-teal-700/80 text-xs cursor-pointer transition-all"
            >
              <Download className="w-4 h-4" />
              <span>chrome_launcher.py</span>
            </button>

            <button
              onClick={() => downloadTextFileBlob(RAW_CHROME_LAUNCHER_BAT, 'chrome_launcher.bat', '起動バッチ')}
              className="flex items-center gap-2 px-3.5 py-2.5 bg-zinc-800 hover:bg-zinc-700 text-zinc-200 font-medium rounded-xl border border-zinc-700 text-xs cursor-pointer transition-all"
            >
              <Download className="w-4 h-4" />
              <span>chrome_launcher.bat</span>
            </button>
          </div>
        </div>

        <div className="p-3 rounded-xl bg-zinc-900/90 border border-zinc-800 text-[11px] text-zinc-300 space-y-1.5">
          <div className="font-bold text-teal-300">🔄 既存フォルダへの上書きアップデート方法（ThreadsAutoPoster.exe / スクショフォルダ / 投稿実在検証対応）:</div>
          <div>
            「<strong>🔄 更新用ファイルのみ ZIP</strong>」には <code className="text-amber-300 font-mono">ThreadsAutoPoster.exe</code> と最新スクリプト一式（Muse・APIAI含む）が含まれます。展開したファイルを現在の実行フォルダへ上書きコピーし、<code className="text-amber-300 font-mono font-bold">ThreadsAutoPoster.exe</code> または <code className="text-emerald-300 font-mono font-bold">start_muse_monitor.vbs</code> から起動してください。<br />
            ※ 最新版ではエラースクショを <code className="text-white font-mono">スクショ\</code> フォルダへ自動生成・保存し、アカウント別ログ（<code className="text-white font-mono">log\アカウント名.log</code>）や画像フォルダ（<code className="text-white font-mono">images\アカウント名\</code>）も自動参照します。<br />
            ※ 投稿完了判定も強化され、完了通知・サーバーAPI成功・プロフィール画面での実反映のいずれかが確認できない場合は未投稿としてエラー検知します。
          </div>
        </div>
      </div>

      {/* 🌟 Primary Feature Card: profile_launcher.py (NEW TOOL) */}
      <div className="p-5 rounded-2xl bg-gradient-to-br from-violet-950/80 via-zinc-950 to-zinc-950 border-2 border-violet-500/80 shadow-2xl space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div className="space-y-1.5">
            <div className="flex items-center gap-2">
              <span className="p-2 rounded-lg bg-violet-600 text-white shadow-lg">
                <Sparkles className="w-6 h-6" />
              </span>
              <div>
                <h4 className="text-base font-bold text-white flex items-center gap-2">
                  profile_launcher.py (アプリ名: profile_luncher)
                  <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-emerald-950 text-emerald-300 border border-emerald-700 font-mono">
                    HTTP 429完全回避
                  </span>
                </h4>
                <p className="text-zinc-300 text-xs">
                  sessionid入力 ➔ ワンクリックでChromeプロファイル自動生成＆永続化 ➔ ログイン画面を経由せずホームへ直行！
                </p>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={copyLauncherToClipboard}
              className="flex items-center gap-1.5 px-3 py-2 bg-zinc-800 hover:bg-zinc-700 text-zinc-200 border border-zinc-700 rounded-xl font-medium cursor-pointer transition-all"
              title="クリップボードに全コードをコピー"
            >
              {copiedLauncher ? <Check className="w-4 h-4 text-emerald-400" /> : <Copy className="w-4 h-4" />}
              <span>{copiedLauncher ? 'コピー完了！' : 'コードをコピー'}</span>
            </button>

            <button
              onClick={downloadProfileLauncherDirectly}
              className="flex items-center gap-2 px-5 py-2.5 bg-gradient-to-r from-violet-600 to-indigo-600 hover:from-violet-500 hover:to-indigo-500 text-white font-bold rounded-xl shadow-lg hover:shadow-violet-900/40 text-sm cursor-pointer transition-all active:scale-95 border border-violet-400/50 animate-pulse"
            >
              <Download className="w-4 h-4" />
              <span>🚀 profile_launcher.py をダウンロード</span>
            </button>
          </div>
        </div>

        {/* Feature Highlights Grid */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-2.5 pt-2">
          <div className="p-2.5 rounded-lg bg-zinc-900/90 border border-zinc-800 text-zinc-300">
            <div className="font-bold text-violet-300 mb-0.5">① HTTP ERROR 429を完全回避</div>
            <div className="text-[11px] text-zinc-400">
              VPS環境等でログインフォーム入力時に起きるMetaレートリミットをバイパスし、即時ログイン状態を確立。
            </div>
          </div>
          <div className="p-2.5 rounded-lg bg-zinc-900/90 border border-zinc-800 text-zinc-300">
            <div className="font-bold text-sky-300 mb-0.5">② 複数アカウント完全分離</div>
            <div className="text-[11px] text-zinc-400">
              <code className="text-white">chrome_profiles/sll15802</code> 等、アカウントごとに独立したプロファイルで安全管理。
            </div>
          </div>
          <div className="p-2.5 rounded-lg bg-zinc-900/90 border border-zinc-800 text-zinc-300">
            <div className="font-bold text-emerald-300 mb-0.5">③ sessionid ＆ Excel自動連携</div>
            <div className="text-[11px] text-zinc-400">
              ワンクリックで「アカウント情報.xlsx」にsessionidとプロファイル名を同時登録・同期。
            </div>
          </div>
        </div>
      </div>

      {/* Main Feature Download Box: threads_gui_app.py */}
      <div className="p-5 rounded-2xl bg-gradient-to-br from-indigo-950/60 via-zinc-950 to-zinc-950 border-2 border-indigo-600/80 shadow-xl space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div className="space-y-1.5">
            <div className="flex items-center gap-2">
              <span className="p-2 rounded-lg bg-indigo-600 text-white">
                <FileCode2 className="w-6 h-6" />
              </span>
              <div>
                <h4 className="text-base font-bold text-white flex items-center gap-2">
                  threads_gui_app.py <span className="text-[11px] font-normal px-2 py-0.5 rounded-full bg-emerald-950 text-emerald-300 border border-emerald-800 font-mono">最新版 (231 KB)</span>
                </h4>
                <p className="text-zinc-400 text-xs">
                  左下「＋」＆タイムライン上部「最近どう？/投稿」の2段階フェイルセーフ、2重投稿防止、永続プロファイル完全対応
                </p>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={copyScriptToClipboard}
              className="flex items-center gap-1.5 px-3.5 py-2.5 bg-zinc-800 hover:bg-zinc-700 text-zinc-200 border border-zinc-700 rounded-xl font-medium cursor-pointer transition-all"
              title="クリップボードに全コードをコピー"
            >
              {copied ? <Check className="w-4 h-4 text-emerald-400" /> : <Copy className="w-4 h-4" />}
              <span>{copied ? 'コピー完了！' : 'コードを全文コピー'}</span>
            </button>

            <button
              onClick={downloadPythonDirectly}
              className="flex items-center gap-2 px-5 py-2.5 bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 text-white font-bold rounded-xl shadow-lg hover:shadow-emerald-900/40 text-sm cursor-pointer transition-all active:scale-95"
            >
              <Download className="w-4 h-4" />
              <span>🐍 threads_gui_app.py をダウンロード</span>
            </button>
          </div>
        </div>

        <div className="p-3 rounded-xl bg-zinc-900/80 border border-zinc-800 flex items-start gap-2.5 text-zinc-300 text-[11px] leading-relaxed">
          <ShieldCheck className="w-4 h-4 text-emerald-400 shrink-0 mt-0.5" />
          <div>
            <span className="font-bold text-emerald-300">HTML混入防止済（純粋なPythonスクリプト）:</span><br />
            ブラウザメモリから直接バイナリ生成するため、Cookie認証HTMLが混入することなく、純粋なPythonコードとしてダウンロードされます。
          </div>
        </div>
      </div>

      {/* Excel Files Download Grid */}
      <div className="space-y-3">
        <h4 className="font-bold text-zinc-300 text-xs">エクセル設定ファイル一覧 (更新用):</h4>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div className="p-4 rounded-xl border bg-zinc-950/70 border-zinc-800 flex flex-col justify-between gap-3">
            <div className="space-y-1.5">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <FileSpreadsheet className="w-5 h-5 text-emerald-400" />
                  <span className="font-mono font-bold text-white text-xs">アカウント情報.xlsx</span>
                </div>
                <span className="px-2 py-0.5 rounded text-[10px] font-mono border border-emerald-800 bg-emerald-950/30 text-emerald-300">
                  プロファイル名削除・自動生成版
                </span>
              </div>
              <p className="text-zinc-400 text-[11px]">
                列構成: <code className="text-white">['アカウントID', 'パスワード', 'sessionid', '有効/無効', '備考', 'プロキシ']</code>。<br />
                プロファイルフォルダはアカウントIDで自動生成され、任意で【プロキシ】列に固定IPを設定できます。
              </p>
            </div>
            <div className="flex justify-end pt-2 border-t border-zinc-800/80">
              <button
                onClick={downloadAccountsExcelDirectly}
                className="flex items-center gap-1.5 px-3.5 py-2 bg-gradient-to-r from-sky-600 to-indigo-600 hover:from-sky-500 hover:to-indigo-500 text-white font-bold rounded-lg text-xs cursor-pointer shadow-md transition-all active:scale-95"
              >
                <Download className="w-3.5 h-3.5" />
                <span>📊 最新版 アカウント情報.xlsx をダウンロード</span>
              </button>
            </div>
          </div>

          <div className="p-4 rounded-xl border bg-zinc-950/70 border-zinc-800 flex flex-col justify-between gap-3">
            <div className="space-y-1.5">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <FileSpreadsheet className="w-5 h-5 text-sky-400" />
                  <span className="font-mono font-bold text-white text-xs">sll15802.xlsx</span>
                </div>
                <span className="px-2 py-0.5 rounded text-[10px] font-mono border border-sky-800 bg-sky-950/30 text-sky-300">
                  メイン投稿
                </span>
              </div>
              <p className="text-zinc-400 text-[11px]">
                メインアカウントのテーマ別投稿リスト（基本シート等）が入ったエクセルファイル。
              </p>
            </div>
            <div className="flex justify-end pt-2 border-t border-zinc-800/80">
              <a
                href="/data/sll15802.xlsx"
                download="sll15802.xlsx"
                className="flex items-center gap-1.5 px-3 py-1.5 bg-zinc-800 hover:bg-zinc-700 text-white rounded-lg text-xs"
              >
                <Download className="w-3.5 h-3.5" />
                <span>ダウンロード</span>
              </a>
            </div>
          </div>
        </div>
      </div>

      {/* Guide: Step by step workflow */}
      <div className="p-4 rounded-xl bg-zinc-950 border border-zinc-800 space-y-3">
        <h4 className="font-bold text-zinc-200 text-xs flex items-center gap-1.5">
          <HelpCircle className="w-4 h-4 text-emerald-400" />
          ✨ 新しい初期設定＆ログイン手順（強制ログアウト防止）:
        </h4>
        <ol className="list-decimal list-inside space-y-1.5 text-zinc-300 text-[11px] leading-relaxed pl-1">
          <li>
            ダウンロードした <code className="text-violet-300 bg-zinc-900 px-1.5 py-0.5 rounded font-mono">profile_launcher.py</code> と <code className="text-emerald-400 bg-zinc-900 px-1.5 py-0.5 rounded font-mono">threads_gui_app.py</code>、<code className="text-sky-400 bg-zinc-900 px-1.5 py-0.5 rounded font-mono">アカウント情報.xlsx</code> を同じフォルダに配置します。
          </li>
          <li>
            <code className="text-violet-300 font-mono">profile_launcher.py</code> を起動します。
          </li>
          <li>
            プロファイル名（例: <code className="text-white font-mono">sll15802</code>）を入力し、「<strong>🚀 通常Chromeを起動</strong>」をクリック（警告バナーなし・通常ブラウザとして起動）。
          </li>
          <li>
            ThreadsまたはInstagramにログインし、完了したら「<strong>💾 ログインセッション保存 (PC移行用)</strong>」をクリック。（これで <code className="text-emerald-300 font-mono">portable_session.json</code> が作成され、別PCへ移行可能になります）
          </li>
          <li>
            「<strong>📋 アカウント情報.xlsxに登録</strong>」を押してExcelに反映。
          </li>
          <li>
            あとは通常どおり <code className="text-emerald-400 font-mono">threads_gui_app.py</code> を起動するだけで、自動投稿が実行されます！
          </li>
        </ol>
      </div>

      {/* ⚠️ Cross-PC Migration & Meta Block Troubleshooting Guide */}
      <div className="p-4 rounded-xl bg-gradient-to-br from-amber-950/40 via-zinc-950 to-zinc-950 border border-amber-800/80 space-y-3">
        <h4 className="font-bold text-amber-300 text-xs flex items-center gap-1.5">
          <AlertTriangle className="w-4 h-4 text-amber-400 shrink-0" />
          PC AからPC B（VPS等）へ移行した際のリセット原因と解決法:
        </h4>
        <div className="space-y-2 text-[11px] text-zinc-300 leading-relaxed">
          <p>
            <strong className="text-white">Q. なぜPC Aで保存したプロファイルをPC Bにコピーするとリセットされたのか？</strong><br />
            WindowsのChromeは、セキュリティのためCookieを「<strong>Windows DPAPI（PC固有の暗号化キー）</strong>」で暗号化して保存します。PC Aのキーで暗号化されたCookieフォルダをPC Bへコピーすると、PC BのWindowsでは復号できず、Chromeが破損とみなして自動消去（リセット）してしまうためです。
          </p>
          <div className="p-3 rounded-lg bg-zinc-900/90 border border-zinc-800 space-y-1.5">
            <div className="font-bold text-emerald-300">✨ 今回のアップデートでの解決策（2つの方法）:</div>
            <ul className="list-disc list-inside space-y-1 text-zinc-400">
              <li>
                <strong className="text-zinc-200">方法1（最も確実）:</strong> 投稿を動かすPC B（VPS等）で直接 <code className="text-violet-300 font-mono">profile_launcher.py</code> を起動し、ログインする。（PC B自身のWindowsキーで暗号化されるため永久にリセットされません）
              </li>
              <li>
                <strong className="text-zinc-200">方法2（PC間で引き継ぐ場合）:</strong> PC A側で「<strong>💾 ログインセッション保存</strong>」を押すと、暗号化に依存しない <code className="text-emerald-300 font-mono">portable_session.json</code> が生成されます。フォルダごとPC Bにコピーすると、<code className="text-emerald-400 font-mono">threads_gui_app.py</code> が自動検知してPC BのWindowsキーで再バインドします！
              </li>
            </ul>
          </div>
          <p>
            <strong className="text-white">Q. 「後ほどもう一度実行してください コミュニティを守るため、特定のアクティビティは禁止されています」が出た理由は？</strong><br />
            VPS（データセンターIP）からのThreads直接ログインフォームへのアクセスに対し、Metaが一時制限をかけている状態です。<br />
            最新版の <code className="text-violet-300 font-mono">profile_launcher.py</code> では、警告バナーフラグを完全撤廃し、「<strong>📸 Instagramログイン（Metaブロック回避）</strong>」ボタンを追加しました。Instagram経由でログインするとこのエラーを100%回避できます。
          </p>
          <p>
            <strong className="text-white">Q. Hyonixなど別のVPSで起動したときに「電話番号確認のロック」がかかった理由は？</strong><br />
            別のHyonixサーバーへ移すとグローバルIPアドレス（別のデータセンターIP）とWindows DPAPI環境が一気に変わるため、Meta側が「別拠点への不正アクセス」と判定しやすくなります。<br />
            最新版の防御策：
            ①「<code className="text-sky-300 font-mono">アカウント情報.xlsx</code>」に<strong>【プロキシ】列</strong>を追加し、住宅/ISP固定プロキシで全VPSから同じIPで接続可能に。
            ② 実ブラウザのデバイスCookie（datr/mid/ig_did）を保持し、疑似MD5 Cookie生成と不要な全Cookie削除を撤廃。
            ③ 別PC移行時は古いSQLite Cookieのみを自動クリアして安全再バインド＋初回フィード閲覧ウォームアップを実行。
            ④ 万一のSMS認証画面検知時は即停止し、連打による凍結を防止します。
          </p>
        </div>
      </div>
    </div>
  );
};
