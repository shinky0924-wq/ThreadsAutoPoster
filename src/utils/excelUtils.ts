import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
  AccountInfo,
  AccountDesignProfile,
  AccountAutoDeleteConfig,
  AutoDeleteRuleConfig,
  AiNgWordItem,
  DetectionSettingsConfig,
  RetrySkipSettingsConfig,
  PostItem,
  DailyGreetingSlot,
  AiPostConfig,
  AiPostHistoryItem,
  AiPromptSections,
} from '../types';
import {
  extractUserIdFromToken,
  createDefaultAiPostConfig,
  createDefaultAiPromptSections,
  createDefaultAutoDeleteConfig,
  normalizeAutoDeleteRule,
  normalizeAutoDeleteUnit,
  AI_ENGINES_META,
  AI_PROMPT_SECTION_META,
  normalizeAiEngineList,
  DEFAULT_AI_NG_WORDS,
  DETECTION_SETTING_DEFS,
  RETRY_SKIP_SETTING_DEFS,
  normalizeDetectionSettings,
  normalizeRetrySkipSettings,
  normalizeAiNgWords,
  parseOnOffBoolean,
  formatOnOffLabel,
} from './spintax';

function normalizeTone(raw?: string): AccountDesignProfile['tone'] | undefined {
  if (!raw) return undefined;
  const v = raw.trim().toLowerCase();
  if (v === 'polite' || v.includes('丁寧') || v.includes('誠実')) return 'polite';
  if (v === 'friendly' || v.includes('フレンド') || v.includes('親近')) return 'friendly';
  if (v === 'expert' || v.includes('プロ') || v.includes('解説')) return 'expert';
  if (v === 'empathetic' || v.includes('共感') || v.includes('エモ')) return 'empathetic';
  return undefined;
}

function normalizeImageStyle(raw?: string): AccountDesignProfile['imageStyle'] | undefined {
  if (!raw) return undefined;
  const v = raw.trim().toLowerCase();
  if (v === 'auto' || v.includes('自動おまかせ') || v.includes('最適化')) return 'auto';
  if (v === 'magazine_clean' || v.includes('雑誌') || v.includes('エディトリアル')) return 'magazine_clean';
  if (v === 'chat_bubble' || v.includes('吹き出し') || v.includes('会話')) return 'chat_bubble';
  if (v === 'neon_night' || v.includes('ネオン')) return 'neon_night';
  if (v === 'step_roadmap' || v.includes('ステップ') || v.includes('ロードマップ')) return 'step_roadmap';
  if (v === 'qa_card' || v.includes('q&a') || v.includes('神回答')) return 'qa_card';
  if (v === 'photo_overlay' || v.includes('写真') || v.includes('文字入れ')) return 'photo_overlay';
  if (v === 'diagram_card' || v.includes('図解')) return 'diagram_card';
  if (v === 'checklist' || v.includes('チェック')) return 'checklist';
  if (v === 'all_mix' || v.includes('全テンプレート')) return 'all_mix';
  if (v === 'mix' || v.includes('ミックス')) return 'mix';
  return undefined;
}

function sanitizeExcelSheetName(name: string): string {
  const cleaned = String(name || '')
    .trim()
    .replace(/[\\/?*[\]:]+/g, '_')
    .replace(/^'+|'+$/g, '')
    .trim();
  return (cleaned || '基本').slice(0, 31);
}

function isDailyGreetingSheet(sname: string, rawRows?: any[][]): boolean {
  const s = String(sname || '').trim();
  const sl = s.toLowerCase();
  if (!s) return false;
  if (rawRows && rawRows.length > 0) {
    const r0 = (rawRows[0] || []).map((c) => String(c ?? ''));
    if (r0.some((c) => c.includes('枠名'))) return true;
    for (let r = 0; r < Math.min(10, rawRows.length); r++) {
      const cells = (rawRows[r] || []).map((c) => String(c ?? '').trim());
      if (cells.some((c) => c === 'ID' || c === 'ステータス' || c === '投稿モード' || c === 'ポスト間隔' || c === 'ツイート間隔')) {
        return false;
      }
    }
  }
  if (['日常ポスト', '日常挨拶', '日常あいさつ', '日常枠', 'あいさつ', '挨拶', 'daily', 'daily_posts', 'dailygreeting'].includes(sl)) {
    return true;
  }
  if (s.includes('日常') && (s.includes('挨拶') || s.includes('あいさつ') || s.includes('枠'))) {
    return true;
  }
  return sl.includes('daily') && sl.includes('post');
}

function isMuseSettingsSheetName(sname: string): boolean {
  const compact = String(sname || '').trim().toLowerCase().replace(/[\s　_\-:=]+/g, '');
  if (!compact) return false;
  return (
    ['muse設定', 'musesetting', 'musesettings', 'muse'].includes(compact) ||
    compact.startsWith('muse設定') ||
    compact.startsWith('muse')
  );
}

function isAiPostSheetName(sname: string): boolean {
  if (isMuseSettingsSheetName(sname)) return false;
  const compact = String(sname || '').trim().toLowerCase().replace(/[\s　_\-]+/g, '');
  if (!compact) return false;
  return compact === 'aiポスト' || compact === 'aipost' || compact === 'aiposts' || compact === 'ai投稿' || compact === 'ai自動投稿';
}

function isAutoDeleteSheetName(sname: string): boolean {
  const compact = String(sname || '').trim().toLowerCase().replace(/[\s　_\-:=]+/g, '');
  if (!compact) return false;
  return (
    ['自動削除設定', '自動削除', 'autodelete', 'autodeletesetting', 'autodeletesettings', '削除設定'].includes(compact) ||
    compact.includes('自動削除設定') ||
    compact.includes('autodelete')
  );
}

function isAiNgSheetName(sname: string): boolean {
  const compact = String(sname || '').trim().toLowerCase().replace(/[\s　_\-:=]+/g, '');
  if (!compact) return false;
  return (
    ['ai出力ng語句', 'ng語句', 'ng設定', 'ngリスト', 'aing', 'aing語句', 'ngwords'].includes(compact) ||
    compact.includes('ai出力ng') ||
    compact.includes('ng語句')
  );
}

function isAiNgWordsSheetName(sname: string): boolean {
  if (isMuseSettingsSheetName(sname)) return false;
  if (isApiAiNgSheetName(sname)) return false;
  return isAiNgSheetName(sname);
}

function isDetectionSettingsSheetName(sname: string): boolean {
  const compact = String(sname || '').trim().toLowerCase().replace(/[\s　_\-:=・]+/g, '');
  if (!compact) return false;
  return (
    compact.includes('検知ログアウト対策') ||
    compact.includes('検知対策') ||
    compact.includes('ログアウト対策') ||
    compact === 'detectionsettings'
  );
}

function isRetrySkipSettingsSheetName(sname: string): boolean {
  const compact = String(sname || '').trim().toLowerCase().replace(/[\s　_\-:=・]+/g, '');
  if (!compact) return false;
  return (
    compact.includes('スキップ再試行') ||
    compact.includes('再試行スキップ') ||
    compact.includes('スキップ設定') ||
    compact === 'retryskipsettings'
  );
}

function isApiAiNgSheetName(sname: string): boolean {
  const compact = String(sname || '').trim().toLowerCase().replace(/[\s　_\-:=]+/g, '');
  if (!compact) return false;
  return (
    ['apiai出力ng語句', 'apiaing語句', 'apiai設定ng語句', 'apiaing'].includes(compact) ||
    (compact.startsWith('apiai') && (compact.includes('ng語句') || compact.includes('ai出力ng') || compact.includes('ng設定')))
  );
}

function isApiAiSheetName(sname: string): boolean {
  if (isApiAiNgSheetName(sname)) return false;
  const compact = String(sname || '').trim().toLowerCase().replace(/[\s　_\-:=]+/g, '');
  if (!compact) return false;
  return ['apiai', 'apiai設定', 'threadsapi'].includes(compact) || compact.startsWith('apiai');
}

function isSystemSheetName(sname: string, rawRows?: any[][]): boolean {
  const s = String(sname || '').trim();
  const sl = s.toLowerCase();
  if (!s) return true;
  if (isAiPostSheetName(s)) return true;
  if (isAutoDeleteSheetName(s)) return true;
  if (isMuseSettingsSheetName(s)) return true;
  if (isApiAiNgSheetName(s)) return true;
  if (isApiAiSheetName(s)) return true;
  if (isAiNgSheetName(s)) return true;
  if (isDetectionSettingsSheetName(s)) return true;
  if (isRetrySkipSettingsSheetName(s)) return true;
  if (
    rawRows &&
    rawRows.slice(0, 6).some((row) =>
      (row || []).some((c) => {
        const t = String(c ?? '');
        return (
          t.includes('自動削除アクション') ||
          t.includes('検知対策項目') ||
          t.includes('スキップ・再試行項目') ||
          t.includes('NG語句 (AI出力') ||
          t.includes('NG語句（AI出力')
        );
      })
    )
  ) {
    return true;
  }
  if (['設定', 'config', 'setting', '基本設定', 'テーマ設定', 'themesetting', 'themeconfig'].some((k) => sl.includes(k))) return true;
  if (isDailyGreetingSheet(s, rawRows)) return true;
  if (s.includes('設計')) return true;
  if (['アカウント情報', 'accountinfo', 'account_info'].some((k) => sl.includes(k))) return true;
  return false;
}

function isLegacyFlatPostSheetName(sname: string): boolean {
  const sl = String(sname || '').trim().toLowerCase();
  return ['投稿リスト', '投稿', 'ポスト', 'post', 'posts', 'tweet', 'tweets', 'postlist'].includes(sl);
}

const FONT_NAME = 'Meiryo UI';

const solidFill = (argb: string): ExcelJS.FillPattern => ({
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb },
  bgColor: { argb },
});

const thinBorder = (argb: string): Partial<ExcelJS.Borders> => ({
  top: { style: 'thin', color: { argb } },
  left: { style: 'thin', color: { argb } },
  bottom: { style: 'thin', color: { argb } },
  right: { style: 'thin', color: { argb } },
});

function estimateRowHeight(text: string, charsPerLine = 32, minH = 26, maxH = 140): number {
  const lines = String(text || '')
    .split('\n')
    .reduce((acc, seg) => acc + Math.max(1, Math.ceil(seg.length / charsPerLine)), 0);
  return Math.max(minH, Math.min(maxH, lines * 18 + 10));
}

function triggerBrowserExcelDownload(buffer: ArrayBuffer, filename: string) {
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export async function buildStyledAccountWorkbook(
  account: AccountInfo,
  posts: PostItem[],
  _dailySlots?: DailyGreetingSlot[]
): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Threads AutoPoster';
  wb.created = new Date();

  const metaHdrFill = solidFill('FF1E3A8A');
  const metaValFill = solidFill('FFDBEAFE');
  const metaMemoFill = solidFill('FFEFF6FF');
  const postHdrFill = solidFill('FF0F766E');
  const idColFill = solidFill('FFF1F5F9');
  const schedColFill = solidFill('FFF0F9FF');
  const oddFill = solidFill('FFFFFFFF');
  const evenFill = solidFill('FFF8FAFC');
  const greenFill = solidFill('FFDCFCE7');
  const amberFill = solidFill('FFFEF3C7');
  const redFill = solidFill('FFFEE2E2');

  const metaBorder = thinBorder('FF60A5FA');
  const hdrBorder = thinBorder('FF334155');
  const dataBorder = thinBorder('FFCBD5E1');

  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const metaValFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF1E3A8A' } };
  const metaMemoFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF334155' } };
  const bodyFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF0F172A' } };
  const idFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF475569' } };
  const greenFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF166534' } };
  const amberFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF92400E' } };
  const redFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF991B1B' } };

  // 0. 共通・アカウント保護設定シート群をExcelタブの一番左へ配置
  //    (1) 自動削除設定（元ツール・Muse・APIAI 全モード共通）
  const delWs = wb.addWorksheet('自動削除設定', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
  });
  populateAutoDeleteWorksheet(delWs, account.autoDeleteConfig);

  //    (2) 検知・ログアウト対策設定（アカウント保護設定）
  const detWs = wb.addWorksheet('検知・ログアウト対策設定', {
    views: [{ state: 'frozen', ySplit: 2, showGridLines: true }],
  });
  populateDetectionSettingsWorksheet(detWs, account.detectionSettings);

  //    (3) スキップ・再試行設定（エラー時保護・再試行設定）
  const rsWs = wb.addWorksheet('スキップ・再試行設定', {
    views: [{ state: 'frozen', ySplit: 2, showGridLines: true }],
  });
  populateRetrySkipWorksheet(rsWs, account.retrySkipSettings);

  // 1. テーマ別投稿シート群 (Excel下部シートタブでテーマ・実行時間・曜日・ポスト間隔・投稿モード・文章を直接管理。設定シートは廃止)
  const themeBuckets = new Map<string, PostItem[]>();
  posts.forEach((p) => {
    const tName = sanitizeExcelSheetName(p.theme || '基本');
    if (!themeBuckets.has(tName)) {
      themeBuckets.set(tName, []);
    }
    themeBuckets.get(tName)!.push(p);
  });
  if (themeBuckets.size === 0) {
    themeBuckets.set('基本', []);
  }

  const postHeaders = [
    'ID',
    'ポスト文章',
    '投稿時間',
    '曜日',
    '削除時間',
    'コミュニティまたはトピック',
    '画像ファイルパス',
    'ステータス',
    '投稿完了日時',
    'エラー内容',
  ];

  themeBuckets.forEach((themePosts, sheetTitle) => {
    const ws = wb.addWorksheet(sheetTitle, {
      views: [{ state: 'frozen', ySplit: 4, showGridLines: true }],
    });

    ws.columns = [
      { width: 16 },
      { width: 56 },
      { width: 24 },
      { width: 20 },
      { width: 18 },
      { width: 26 },
      { width: 26 },
      { width: 18 },
      { width: 22 },
      { width: 30 },
    ];

    const firstSlot = themePosts.find((p) => p.themeTimeSlot || p.timeSlot)?.themeTimeSlot || themePosts.find((p) => p.timeSlot)?.timeSlot || account.activeHours || '0:00-0:00';
    const firstWeekdays = themePosts.find((p) => p.themeWeekdays || p.weekdays)?.themeWeekdays || themePosts.find((p) => p.weekdays)?.weekdays || '毎日';
    const intervalStr =
      themePosts.find((p) => p.intervalStr)?.intervalStr ||
      `${account.minIntervalMinutes}〜${account.maxIntervalMinutes}分`;
    const firstMode = themePosts.find((p) => p.mode !== undefined)?.mode ?? account.mode ?? 1;
    const modeStr = firstMode === 0 ? '0: 上から順' : '1: ランダム';

    // Row 1: 上部テーマ設定ヘッダー (紺)
    const metaHeaders = ['実行時間', '曜日', 'ポスト間隔', '投稿モード', '有効/無効', 'メモ'];
    const r1 = ws.getRow(1);
    r1.height = 26;
    metaHeaders.forEach((lbl, idx) => {
      const cell = r1.getCell(idx + 1);
      cell.value = lbl;
      cell.fill = metaHdrFill;
      cell.font = hdrFont;
      cell.border = hdrBorder;
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      if (lbl === '投稿モード') {
        cell.note = '【投稿モード】数字だけでもOK\n0 (または 0: 上から順) : シートの上から順番に投稿\n1 (または 1: ランダム) : 未投稿からランダムに投稿';
      }
    });

    // Row 2: 上部テーマ設定値 (アイスブルー + 有効緑)
    const metaValues = [
      firstSlot,
      firstWeekdays,
      intervalStr,
      modeStr,
      '有効',
      '投稿モード: 0=上から順 / 1=ランダム (数字だけでもOK) ｜ 下のシートを追加・複製するとテーマ別に管理できます',
    ];
    const r2 = ws.getRow(2);
    r2.height = 36;
    metaValues.forEach((val, idx) => {
      const cell = r2.getCell(idx + 1);
      cell.value = val;
      cell.border = metaBorder;
      if (idx === 4) {
        cell.fill = greenFill;
        cell.font = greenFont;
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      } else if (idx === 5) {
        cell.fill = metaMemoFill;
        cell.font = metaMemoFont;
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      } else {
        cell.fill = metaValFill;
        cell.font = metaValFont;
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      }
    });

    // Row 3: 見やすい空白セパレーター
    ws.getRow(3).height = 12;

    // Row 4: 投稿一覧テーブルヘッダー (ディープティール)
    const r4 = ws.getRow(4);
    r4.height = 28;
    postHeaders.forEach((lbl, idx) => {
      const cell = r4.getCell(idx + 1);
      cell.value = lbl;
      cell.fill = postHdrFill;
      cell.font = hdrFont;
      cell.border = hdrBorder;
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      if (lbl === '投稿時間') {
        cell.note = '【各ポストの投稿時間指定（上の「実行時間」より優先）】\n例: 7～10 / 9時～12時 / 18:00-22:00 / 終日\n空欄の場合はシート上部の「実行時間」設定に従います。\n（※上の実行時間が「12:00-15:00」でも、ここが「18～21」なら18～21時に投稿されます）';
      }
      if (lbl === '曜日') {
        cell.note = '【各ポストの曜日指定（上の「曜日」より優先）】\n例: 月 / 月～木 / 月～金 / 月,木,金\n空欄の場合はシート上部の「曜日」設定に従います。\n（※上の曜日が「火」でも、ここが「水」なら水曜日に投稿されます）';
      }
      if (lbl === '削除時間') {
        cell.note = '【投稿後の自動削除タイマー（ランダム時間）】\n例: 30～60 (分) / 1～3時間 / 10～30秒 / 45分\n空欄または「0」「削除しない」でポストを削除せず残します。\n指定すると投稿完了後、指定範囲からランダムに選んだ時間後に自動削除します。';
      }
    });

    // Row 5〜バッファ行 (120行以上まで色・枠線を事前配置して削除時も消えない)
    const endRow = Math.max(4 + themePosts.length + 60, 124);
    for (let rIdx = 5; rIdx <= endRow; rIdx++) {
      const pIdx = rIdx - 5;
      const p = pIdx < themePosts.length ? themePosts[pIdx] : null;
      const row = ws.getRow(rIdx);
      const isEven = (rIdx - 4) % 2 === 0;
      const baseFill = isEven ? evenFill : oddFill;

      const vals: (string | number)[] = p
        ? [
            p.id ?? pIdx + 1,
            p.text,
            p.timeSlot || '',
            p.weekdays || '',
            p.deleteAfter || '',
            p.topic || '',
            p.imagePath || '',
            p.status,
            p.completedAt || '',
            p.errorMessage || '',
          ]
        : ['', '', '', '', '', '', '', '', '', ''];

      for (let c = 1; c <= 10; c++) {
        const cell = row.getCell(c);
        cell.value = vals[c - 1];
        cell.border = dataBorder;
        if (c === 3 || c === 4 || c === 5) {
          cell.numFmt = '@';
        }

        if (c === 1 || c === 3 || c === 4 || c === 5 || c === 8) {
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        } else if (c === 2 || c === 10) {
          cell.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };
        } else {
          cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
        }

        if (c === 8 && vals[7]) {
          const st = String(vals[7]);
          if (st.includes('完了') || st.includes('削除')) {
            cell.fill = greenFill;
            cell.font = greenFont;
          } else if (st.includes('エラー')) {
            cell.fill = redFill;
            cell.font = redFont;
          } else {
            cell.fill = amberFill;
            cell.font = amberFont;
          }
        } else if (c === 1) {
          cell.fill = idColFill;
          cell.font = idFont;
        } else if (c === 3 || c === 4 || c === 5) {
          cell.fill = schedColFill;
          cell.font = bodyFont;
        } else {
          cell.fill = baseFill;
          cell.font = bodyFont;
        }
      }

      row.height = p ? estimateRowHeight(p.text, 34, 34, 140) : 24;
    }

    // Excelネイティブ条件付き書式（セル内容を変更・削除しても色が追従）
    const cfEndRow = Math.max(endRow + 200, 500);
    ws.addConditionalFormatting({
      ref: `H5:H${cfEndRow}`,
      rules: [
        { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"投稿完了"'], style: { fill: greenFill, font: greenFont } },
        { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"投稿完了(削除済)"'], style: { fill: greenFill, font: greenFont } },
        { type: 'cellIs', operator: 'equal', priority: 3, formulae: ['"未投稿"'], style: { fill: amberFill, font: amberFont } },
        { type: 'cellIs', operator: 'equal', priority: 4, formulae: ['"エラー"'], style: { fill: redFill, font: redFont } },
      ],
    });
    ws.addConditionalFormatting({
      ref: 'E2',
      rules: [
        { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"有効"'], style: { fill: greenFill, font: greenFont } },
        { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"無効"'], style: { fill: redFill, font: redFont } },
      ],
    });
  });

  // 2. AIポスト専用シート（固定ポストとは完全別管理・画像レイアウト完全準拠 A:E構成）
  const aiWs = wb.addWorksheet('AIポスト', {
    views: [{ state: 'frozen', ySplit: 8, showGridLines: true }],
  });
  populateAiPostWorksheet(aiWs, account.aiPostConfig, account.aiPostHistory);

  // 3. AI出力NG語句シート（暗赤ヘッダー・1=ON/0=OFF個別トグル・メモ3列レイアウト）
  const ngWs = wb.addWorksheet('AI出力NG語句', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
  });
  if (account.aiNgWords && account.aiNgWords.length > 0) {
    populateAiNgWordsWorksheet(ngWs, account.aiNgWords);
  } else {
    populateAiNgWorksheet(ngWs);
  }

  // 5. Muse設定シート（Muse専用マスターON/OFF・プロキシ・Muse URL・送信プロンプト管理）
  const museWs = wb.addWorksheet('Muse設定', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
  });
  populateMuseSettingsWorksheet(museWs, account);

  // 6. Muse設定基本シート（Muse専用の固定ポストシート。既存ツールの『基本』と完全分離）
  const museBasicWs = wb.addWorksheet('Muse設定基本', {
    views: [{ state: 'frozen', ySplit: 4, showGridLines: true }],
  });
  populateMuseBasicWorksheet(museBasicWs, account);

  // 7. Muse設定AIポストシート（Muse専用のAIポストシート。既存ツールの『AIポスト』と完全分離）
  const museAiWs = wb.addWorksheet('Muse設定AIポスト', {
    views: [{ state: 'frozen', ySplit: 8, showGridLines: true }],
  });
  populateAiPostWorksheet(
    museAiWs,
    {
      ...createDefaultAiPostConfig(),
      enabled: false,
      memo: '【Muse専用】AIポストシート（既存ツールの『AIポスト』とは完全分離。使うとき「有効」に変更）',
    },
    []
  );

  // 8. Muse設定AI出力NG語句シート（Muse専用のNG語句シート。既存ツールの『AI出力NG語句』と完全分離）
  const museNgWs = wb.addWorksheet('Muse設定AI出力NG語句', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
  });
  populateAiNgWorksheet(museNgWs);

  // 9. アカウント設定シート（Threads公式API・スケジュール・AIエンジン設定）
  const apiaiWs = wb.addWorksheet('アカウント設定', {
    views: [{ state: 'frozen', ySplit: 2, showGridLines: true }],
    properties: { tabColor: { argb: 'FF0F766E' } },
  });
  populateApiAiWorksheet(apiaiWs, account);

  // 10. AIプロンプトシート（13項目のAIプロンプト設定）
  const aiPromptWs = wb.addWorksheet('AIプロンプト', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
    properties: { tabColor: { argb: 'FF4C1D95' } },
  });
  populateAiPromptWorksheet(aiPromptWs);

  // 11. 出力NGワードシート（APIAI専用のNGワードシート）
  const apiaiNgWs = wb.addWorksheet('出力NGワード', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
    properties: { tabColor: { argb: 'FFB91C1C' } },
  });
  populateAiNgWorksheet(apiaiNgWs);

  // 12. ログシート（公式API投稿・削除ログ専用シート）
  const apiLogWs = wb.addWorksheet('ログ', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
    properties: { tabColor: { argb: 'FF312E81' } },
  });
  populateApiLogWorksheet(apiLogWs);

  return wb;
}

export function populateMuseBasicWorksheet(
  ws: ExcelJS.Worksheet,
  account?: Partial<AccountInfo>
): void {
  ws.views = [{ state: 'frozen', ySplit: 4, showGridLines: true }];
  ws.columns = [
    { width: 12 },
    { width: 56 },
    { width: 20 },
    { width: 16 },
    { width: 18 },
    { width: 24 },
    { width: 24 },
    { width: 16 },
    { width: 22 },
    { width: 28 },
  ];

  const metaHdrFill = solidFill('FF4C1D95');
  const metaValFill = solidFill('FFEDE9FE');
  const postHdrFill = solidFill('FF5B21B6');
  const idColFill = solidFill('FFF1F5F9');
  const schedColFill = solidFill('FFF5F3FF');
  const oddFill = solidFill('FFFFFFFF');
  const evenFill = solidFill('FFF8FAFC');
  const greenFill = solidFill('FFDCFCE7');
  const amberFill = solidFill('FFFEF3C7');
  const redFill = solidFill('FFFEE2E2');

  const hdrBorder = thinBorder('FF312E81');
  const dataBorder = thinBorder('FFCBD5E1');
  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const metaValFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF312E81' } };
  const bodyFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF0F172A' } };
  const greenFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF166534' } };
  const amberFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF92400E' } };
  const redFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF991B1B' } };

  const intervalVal =
    account?.minIntervalMinutes && account?.maxIntervalMinutes
      ? `${account.minIntervalMinutes}〜${account.maxIntervalMinutes}分`
      : '60〜180分';

  const metaHeaders = ['実行時間', '曜日', 'ポスト間隔', '投稿モード', '有効/無効', 'メモ'];
  const r1 = ws.getRow(1);
  r1.height = 26;
  metaHeaders.forEach((lbl, idx) => {
    const cell = r1.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = metaHdrFill;
    cell.font = hdrFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  const metaValues = [
    account?.activeHours || '0:00-0:00',
    '毎日',
    intervalVal,
    '0: 上から順',
    '有効',
    '【Muse専用】固定ポストシート（既存ツールの『基本』とは完全分離。下の表にMuse用投稿文を記入）',
  ];
  const r2 = ws.getRow(2);
  r2.height = 34;
  metaValues.forEach((val, idx) => {
    const cell = r2.getCell(idx + 1);
    cell.value = val;
    cell.border = dataBorder;
    if (idx === 4) {
      cell.fill = greenFill;
      cell.font = greenFont;
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    } else {
      cell.fill = metaValFill;
      cell.font = metaValFont;
      cell.alignment = { horizontal: idx === 5 ? 'left' : 'center', vertical: 'middle', wrapText: true };
    }
  });

  ws.getRow(3).height = 12;

  const postHeaders = [
    'ID',
    'ポスト文章',
    '投稿時間',
    '曜日',
    '削除時間',
    'コミュニティまたはトピック',
    '画像ファイルパス',
    'ステータス',
    '投稿完了日時',
    'エラー内容',
  ];
  const r4 = ws.getRow(4);
  r4.height = 28;
  postHeaders.forEach((lbl, idx) => {
    const cell = r4.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = postHdrFill;
    cell.font = hdrFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  for (let rIdx = 5; rIdx <= 64; rIdx++) {
    const row = ws.getRow(rIdx);
    row.height = 24;
    const baseFill = rIdx % 2 === 1 ? oddFill : evenFill;
    for (let c = 1; c <= 10; c++) {
      const cell = row.getCell(c);
      cell.value = '';
      cell.border = dataBorder;
      cell.font = bodyFont;
      if (c === 3 || c === 4 || c === 5) cell.numFmt = '@';
      if (c === 1) {
        cell.fill = idColFill;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (c === 3 || c === 4 || c === 5) {
        cell.fill = schedColFill;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (c === 8) {
        cell.fill = baseFill;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else {
        cell.fill = baseFill;
        cell.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };
      }
    }
  }

  ws.addConditionalFormatting({
    ref: 'H5:H300',
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"投稿済"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"投稿完了"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 3, formulae: ['"未投稿"'], style: { fill: amberFill, font: amberFont } },
      { type: 'cellIs', operator: 'equal', priority: 4, formulae: ['"エラー"'], style: { fill: redFill, font: redFont } },
    ],
  });
  ws.addConditionalFormatting({
    ref: 'E2',
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"有効"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"無効"'], style: { fill: redFill, font: redFont } },
    ],
  });
}

export const DEFAULT_AI_NG_ROWS: Array<[string, '1=ON' | '0=OFF', string]> = [
  ['この投稿者に向けて', '1=ON', 'AI作成拒否の定型前置き'],
  ['作成することはできません', '1=ON', 'AI作成拒否文'],
  ['できかねます', '1=ON', 'AI拒否表現'],
  ['成人確認を徹底し', '1=ON', 'AI倫理ガイドライン定型文'],
  ['法令遵守について事実だけを明示', '1=ON', 'AI倫理ガイドライン定型文'],
  ['お応えできません', '1=ON', 'AIリクエスト拒否'],
  ['控えさせていただきます', '1=ON', 'AI作成拒否表現'],
  ['ポリシーに反する', '1=ON', 'AIポリシー違反警告'],
  ['ガイドラインに違反', '1=ON', 'AIガイドライン警告'],
  ['I cannot create', '1=ON', '英語AI作成拒否'],
  ["I'm sorry, but", '1=ON', '英語AI拒否前置き'],
];

export function populateAiNgWorksheet(
  ws: ExcelJS.Worksheet,
  rows: Array<[string, string, string]> = DEFAULT_AI_NG_ROWS
): void {
  ws.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
  ws.columns = [
    { width: 42 },
    { width: 18 },
    { width: 34 },
  ];

  const hdrFill = solidFill('FF8B1A1A');
  const roseFill = solidFill('FFFFF5F5');
  const whiteFill = solidFill('FFFFFFFF');
  const offFill = solidFill('FFF1F5F9');
  const hdrBorder = thinBorder('FF6B1111');
  const dataBorder = thinBorder('FFCBD5E1');

  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const phraseFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF111827' } };
  const onFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF111827' } };
  const offFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF64748B' } };
  const memoFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF1F2937' } };

  const headers = ['NG語句 (AI出力に含まれたらスキップ)', '有効(1=ON/0=OFF)', 'メモ・備考'];
  const r1 = ws.getRow(1);
  r1.height = 28;
  headers.forEach((lbl, idx) => {
    const cell = r1.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = hdrFill;
    cell.font = hdrFont;
    cell.border = hdrBorder;
    cell.alignment = {
      horizontal: idx === 1 ? 'center' : 'left',
      vertical: 'middle',
      wrapText: true,
    };
    if (idx === 1) {
      cell.note = '1=ON（または 1 / ON / 有効）で有効、0=OFF（または 0 / OFF / 無効）で一時無効化できます。';
    }
  });

  const totalRows = rows.length + 25;
  for (let i = 0; i < totalRows; i++) {
    const rIdx = i + 2;
    const row = ws.getRow(rIdx);
    row.height = 26;
    const item = i < rows.length ? rows[i] : ['', '', ''];
    const [phrase, statusVal, memo] = item;
    const isOff = statusVal.trim().startsWith('0') || statusVal.trim().toUpperCase() === 'OFF';

    const c1 = row.getCell(1);
    c1.value = phrase;
    c1.fill = roseFill;
    c1.font = phraseFont;
    c1.border = dataBorder;
    c1.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

    const c2 = row.getCell(2);
    c2.value = statusVal;
    c2.fill = statusVal ? (isOff ? offFill : roseFill) : roseFill;
    c2.font = isOff ? offFont : onFont;
    c2.border = dataBorder;
    c2.numFmt = '@';
    c2.alignment = { horizontal: 'right', vertical: 'middle' };

    const c3 = row.getCell(3);
    c3.value = memo;
    c3.fill = whiteFill;
    c3.font = memoFont;
    c3.border = dataBorder;
    c3.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  }

  const cfEnd = Math.max(totalRows + 20, 80);
  ws.addConditionalFormatting({
    ref: `B2:B${cfEnd}`,
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"1=ON"'], style: { fill: roseFill, font: onFont } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"0=OFF"'], style: { fill: offFill, font: offFont } },
    ],
  });
}

export function populateMuseSettingsWorksheet(
  ws: ExcelJS.Worksheet,
  account?: Partial<AccountInfo>
): void {
  ws.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
  ws.columns = [
    { width: 26 },
    { width: 14 },
    { width: 42 },
    { width: 62 },
  ];

  const hdrFill = solidFill('FF4C1D95');
  const keyFill = solidFill('FFF5F3FF');
  const valFill = solidFill('FFFFFFFF');
  const memoFill = solidFill('FFF8FAFC');
  const greenFill = solidFill('FFDCFCE7');
  const redFill = solidFill('FFFEE2E2');
  const hdrBorder = thinBorder('FF312E81');
  const dataBorder = thinBorder('FFCBD5E1');

  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const keyFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF312E81' } };
  const valFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF0F172A' } };
  const memoFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF475569' } };
  const greenFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF166534' } };
  const redFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF991B1B' } };

  const headers = ['設定項目', 'ON/OFF', '設定値', '説明・Muse向けメモ'];
  const r1 = ws.getRow(1);
  r1.height = 28;
  headers.forEach((lbl, idx) => {
    const cell = r1.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = hdrFill;
    cell.font = hdrFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    if (lbl === 'ON/OFF') {
      cell.note = 'ON または OFF（1 / 0、有効 / 無効 も可）でアカウント単位の機能切替ができます。';
    }
  });

  const intervalVal =
    account?.minIntervalMinutes && account?.maxIntervalMinutes
      ? `${account.minIntervalMinutes}〜${account.maxIntervalMinutes}分`
      : '60〜180分';
  const autoDelOn = Boolean(account?.autoDeleteConfig?.fixed?.enabled || account?.autoDeleteConfig?.ai?.enabled);
  const proxyVal = String(account?.proxy || '').trim();

  const defaultRows: Array<[string, 'ON' | 'OFF', string, string]> = [
    ['Museアカウント有効', account?.enabled === false ? 'OFF' : 'ON', '', 'ON: このアカウントのMuseペインを起動 / OFF: 起動対象から除外'],
    ['Muse自動送信', 'ON', intervalVal, 'ON/OFFでこのアカウントのMuse自動送信を制御（既定の待機間隔）'],
    ['無限ループ投稿', 'ON', '1', 'ON: 全件投稿後に自動で未投稿へ戻して無限ループ / OFF: 1周で停止'],
    ['省トークン新規チャット切替', 'ON', '1', 'ON: 設定件数ごとに新規チャットを開いてMuseトークン消費を最小化 (1=毎回新規)'],
    ['AI専用ウィンドウ連携', 'ON', 'ai_window_first', 'ON: Duck.ai等の別ウィンドウで本文生成→Museへ極短送信 / OFF: API優先'],
    ['AI出力NG語句フィルタ', 'ON', 'Muse設定AI出力NG語句シート参照', 'ON: Muse送信前にPC側でNG語句をブロック（Museトークン消費0。詳細は『Muse設定AI出力NG語句』シート）'],
    ['スキップ・再試行制御', 'ON', '再試行0回 / 連続3回で休止', 'ON: エラー時にスキップ＆連続エラー保護（再試行0回で追加トークン0）'],
    ['左ペイン自動削除', autoDelOn ? 'ON' : 'OFF', '自動削除設定シート参照', 'ON: 左ペインThreads画面から直接削除（Museトークン消費0。詳細時間は自動削除設定シート）'],
    ['追加NG語句 (アカウント別)', 'OFF', '', 'ON時、カンマ区切りで記入した語句をこのアカウント専用NG語句へ追加'],
    ['プロキシ (任意)', proxyVal ? 'ON' : 'OFF', proxyVal, 'ON時、設定値のプロキシで接続（例: http://user:pass@ip:port / ip:port:user:pass）'],
    ['Muse URL (空欄=既定)', 'OFF', '', 'ON時、設定値のMuse URLを使用（空欄時はmuse_config.jsonの既定URLを使用）'],
    [
      'Muse送信プロンプト',
      'ON',
      '以下の文章を一切改変せず、そのままThreadsに投稿してください。\n\n{text}',
      'Museへ渡す極短プロンプト（{text}が投稿本文に置換されます）',
    ],
  ];

  defaultRows.forEach(([key, onoff, val, memo], idx) => {
    const rIdx = idx + 2;
    const row = ws.getRow(rIdx);
    const isOn = onoff === 'ON';
    [key, onoff, val, memo].forEach((v, cIdx) => {
      const cell = row.getCell(cIdx + 1);
      cell.value = v;
      cell.border = dataBorder;
      if (cIdx === 0) {
        cell.fill = keyFill;
        cell.font = keyFont;
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      } else if (cIdx === 1) {
        cell.fill = isOn ? greenFill : redFill;
        cell.font = isOn ? greenFont : redFont;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (cIdx === 2) {
        cell.fill = valFill;
        cell.font = valFont;
        cell.numFmt = '@';
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      } else {
        cell.fill = memoFill;
        cell.font = memoFont;
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      }
    });
    row.height = val.includes('\n') ? 38 : 28;
  });

  ws.addConditionalFormatting({
    ref: 'B2:B20',
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"ON"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"OFF"'], style: { fill: redFill, font: redFont } },
    ],
  });
}

export function populateApiAiWorksheet(
  ws: ExcelJS.Worksheet,
  account?: Partial<AccountInfo>
): void {
  ws.views = [{ state: 'frozen', ySplit: 2, showGridLines: true }];
  ws.columns = [
    { width: 28 },
    { width: 28 },
    { width: 38 },
    { width: 26 },
    { width: 34 },
    { width: 24 },
    { width: 24 },
  ];

  const oddFill = solidFill('FFFFFFFF');
  const greenFill = solidFill('FFDCFCE7');
  const redFill = solidFill('FFFEE2E2');
  const aiPurpleHdr = solidFill('FF432889');
  const aiLavenderVal = solidFill('FFEDE9FE');
  const aiNavyHdr = solidFill('FF231F5E');
  const aiGuideBg = solidFill('FFFAF9FF');
  const aiTealHdr = solidFill('FF0F766E');
  const aiTealVal = solidFill('FFF0FDFA');

  const topPurpleBorder = thinBorder('FF312E81');
  const gridThinBorder = thinBorder('FFCBD5E1');
  const guideDashedBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'dashed', color: { argb: 'FF94A3B8' } },
    left: { style: 'dashed', color: { argb: 'FF94A3B8' } },
    bottom: { style: 'dashed', color: { argb: 'FF94A3B8' } },
    right: { style: 'dashed', color: { argb: 'FF94A3B8' } },
  };

  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const valPurpleFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF4338CA' } };
  const engineValFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF312E81' } };
  const valNormalFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF0F172A' } };
  const guideFontBold: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FF312E81' } };
  const guideFontNormal: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF312E81' } };
  const secLabelFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F172A' } };
  const secDescFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF475569' } };
  const greenFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF166534' } };
  const redFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF991B1B' } };

  const intervalVal =
    account?.minIntervalMinutes && account?.maxIntervalMinutes
      ? `${account.minIntervalMinutes}〜${account.maxIntervalMinutes}分`
      : '120〜360分';
  const uidVal = String(account?.userId || '').trim();

  // Row 1-2: スケジュール・有効/無効・メモ・1日の最大投稿数・トークン自動延長日数
  const r1 = ws.getRow(1);
  r1.height = 28;
  [
    '実行時間',
    '曜日',
    'ポスト間隔',
    '有効/無効',
    'メモ',
    '1日の最大投稿数(0=無制限)',
    'トークン自動延長日数(0=OFF)',
  ].forEach((lbl, idx) => {
    const cell = r1.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = idx === 6 ? aiTealHdr : aiPurpleHdr;
    cell.font = hdrFont;
    cell.border = topPurpleBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  const r2 = ws.getRow(2);
  r2.height = 36;
  const r2Vals = [
    account?.activeHours || '0:00-0:00',
    '毎日',
    intervalVal,
    '無効',
    '【アカウント設定】A8にトークン、E4にAIキーを入れ、D2を「有効」に変更（プロンプトは隣シート「AIプロンプト」）',
    '5',
    '30',
  ];
  r2Vals.forEach((v, idx) => {
    const cell = r2.getCell(idx + 1);
    cell.value = v;
    cell.border = gridThinBorder;
    if (idx === 3) {
      cell.fill = redFill;
      cell.font = redFont;
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    } else if (idx === 6) {
      cell.fill = aiTealVal;
      cell.font = secLabelFont;
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    } else if (idx === 4) {
      cell.fill = aiLavenderVal;
      cell.font = valPurpleFont;
      cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    } else {
      cell.fill = aiLavenderVal;
      cell.font = valPurpleFont;
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
  });

  // Row 3-4: AIエンジン設定バー
  const r3 = ws.getRow(3);
  r3.height = 32;
  [
    'AIエンジン',
    'AIモデル名(空欄=既定自動)',
    'AIフォールバック候補(空欄=自動切替/off=切替なし)',
    'AI専用ウィンドウ表示(1=ON/0=OFF)',
    'AI APIキー / 接続URL',
    'AI失敗時リトライ回数',
  ].forEach((lbl, idx) => {
    const cell = r3.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = aiNavyHdr;
    cell.font = hdrFont;
    cell.border = topPurpleBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  const r4 = ws.getRow(4);
  r4.height = 30;
  ['duckai, gemini, pollinations', '', '', '0', '', '2'].forEach((v, idx) => {
    const cell = r4.getCell(idx + 1);
    cell.value = v;
    cell.fill = idx === 3 ? solidFill('FFF1F5F9') : oddFill;
    cell.font = idx === 0 || idx === 5 ? engineValFont : valNormalFont;
    cell.border = gridThinBorder;
    cell.numFmt = '@';
    cell.alignment = { horizontal: idx === 4 ? 'left' : 'center', vertical: 'middle', wrapText: true };
  });

  // Row 5-6: AIエンジン案内ガイド帯（画像と同一の順番・表記）
  ws.mergeCells('A5:F5');
  ws.mergeCells('A6:F6');
  const r5 = ws.getRow(5);
  r5.height = 34;
  r5.getCell(1).value =
    '【ログイン不要(優先7種): duckai / gemini / venice / plai / deepai / copilot / pollinations】 ｜ 【API・その他(13種): groq / gemini / chatgpt / grok / claude / perplexity / deepseek / qwen / mistral / openrouter / ollama / lmstudio / chrome_builtin】';
  const r6 = ws.getRow(6);
  r6.height = 24;
  r6.getCell(1).value =
    '【カンマ(,)複数指定・自動切替】例) エンジン: duckai, gemini, venice ／ 失敗時はログイン不要優先で自動切替（モデル・APIも「,」複数指定可）';
  [r5, r6].forEach((row, rIdx) => {
    for (let c = 1; c <= 6; c++) {
      const cell = row.getCell(c);
      cell.fill = aiGuideBg;
      cell.font = rIdx === 0 ? guideFontBold : guideFontNormal;
      cell.border = guideDashedBorder;
      cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    }
  });

  // Row 7-8: Threads公式API 認証情報バー
  const r7 = ws.getRow(7);
  r7.height = 30;
  [
    'Threadsアクセストークン (長期60日)',
    'ThreadsユーザーID (空欄=自動取得)',
    'Threads App Secret (任意・長期変換用)',
    '返信制御 (reply_control)',
    'トークン最終更新 / 備考',
  ].forEach((lbl, idx) => {
    const cell = r7.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = aiTealHdr;
    cell.font = hdrFont;
    cell.border = gridThinBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  const r8 = ws.getRow(8);
  r8.height = 28;
  ['', uidVal, '', 'everyone', ''].forEach((v, idx) => {
    const cell = r8.getCell(idx + 1);
    cell.value = v;
    cell.fill = aiTealVal;
    cell.font = idx === 0 ? secLabelFont : valNormalFont;
    cell.border = gridThinBorder;
    cell.numFmt = '@';
    cell.alignment = { horizontal: idx === 1 || idx === 3 ? 'center' : 'left', vertical: 'middle', wrapText: true };
  });

  // Row 9: コミュニティまたはトピック
  ws.mergeCells('B9:C9');
  ws.mergeCells('D9:E9');
  const r9 = ws.getRow(9);
  r9.height = 28;
  const tpLbl = r9.getCell(1);
  tpLbl.value = 'コミュニティまたはトピック';
  tpLbl.fill = aiTealHdr;
  tpLbl.font = hdrFont;
  tpLbl.border = gridThinBorder;
  tpLbl.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  r9.getCell(2).value = '';
  for (let c = 2; c <= 3; c++) {
    const cell = r9.getCell(c);
    cell.fill = aiTealVal;
    cell.font = valNormalFont;
    cell.border = gridThinBorder;
    cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  }
  r9.getCell(4).value = 'Threads公式APIの topic_tag として付与（空欄時はトピックなし）';
  for (let c = 4; c <= 5; c++) {
    const cell = r9.getCell(c);
    cell.fill = oddFill;
    cell.font = secDescFont;
    cell.border = gridThinBorder;
    cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  }

  ws.addConditionalFormatting({
    ref: 'D2',
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"有効"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"無効"'], style: { fill: redFill, font: redFont } },
    ],
  });
}

export function populateAiPromptWorksheet(ws: ExcelJS.Worksheet): void {
  ws.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
  ws.columns = [
    { width: 30 },
    { width: 66 },
    { width: 46 },
  ];

  const aiTblIndigoHdr = solidFill('FF312E81');
  const oddFill = solidFill('FFFFFFFF');
  const topPurpleBorder = thinBorder('FF312E81');
  const gridThinBorder = thinBorder('FFCBD5E1');

  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const secLabelFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F172A' } };
  const valNormalFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF0F172A' } };
  const secDescFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF475569' } };

  const r1 = ws.getRow(1);
  r1.height = 28;
  ['プロンプト項目 (AI送信順)', 'AIへ送る設定内容 (ここを編集)', '各項目の説明'].forEach((lbl, idx) => {
    const cell = r1.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = aiTblIndigoHdr;
    cell.font = hdrFont;
    cell.border = topPurpleBorder;
    cell.alignment = { horizontal: 'left', vertical: 'middle' };
  });

  const APIAI_PROMPT_ROWS: Array<{ label: string; defaultValue: string; description: string; left: string; mid: string }> = [
    {
      label: '導入文',
      defaultValue: '以下の内容を確認したうえで、設定されたキャラ・指示に沿った魅力的なスレッズのポストのメッセージを作成してください。',
      description: 'AIへ渡す全体の導入文（空欄時はスキップ／入力時は「1.【導入文】」として送信）',
      left: 'FFFFEDD5',
      mid: 'FFFFF7ED',
    },
    {
      label: 'あなたの役割',
      defaultValue: 'あなたは読者の悩みや関心に寄り添いながら、分かりやすく魅力的な日本語のThreads(スレッズ)投稿を作成するプロのSNS運用担当です。',
      description: 'AIにどのような立場で投稿を作成させるかを設定します（空欄時はスキップ）',
      left: 'FFEDE9FE',
      mid: 'FFF5F3FF',
    },
    {
      label: 'キャラ設定・発信スタンス',
      defaultValue: '親しみやすく誠実で、現場目線のリアルな体験を分かりやすく伝える発信者。',
      description: 'アカウントの人物像・性格・発信スタンスを設定します（空欄時はスキップ）',
      left: 'FFE0EAFF',
      mid: 'FFF5F8FF',
    },
    {
      label: '口調・文体ルール',
      defaultValue: '丁寧で温かみのある自然な話し言葉（「〜ですよね」「〜してみてください」）。押しつけがましさは出さない。',
      description: '語尾や口調・文体のルールを設定します（空欄時はスキップ）',
      left: 'FFFEF3C7',
      mid: 'FFFFFBEB',
    },
    {
      label: 'ターゲット層',
      defaultValue: '日々の暮らしや仕事を少し良くしたいと思っている20〜40代のユーザー。小さな悩みや気づきに共感しやすい層。',
      description: '誰に向けて発信するのか（読者の属性・悩み・興味関心）を設定します（空欄時はスキップ）',
      left: 'FFE0F2FE',
      mid: 'FFF0F9FF',
    },
    {
      label: 'ポストの目的',
      defaultValue: '読者の疑問や不安を和らげ、安心感と信頼を積み重ねながら自然な共感・保存・プロフィール確認につなげること。',
      description: '発信によって何を達成したいのかを設定します（空欄時はスキップ）',
      left: 'FFFAE8FF',
      mid: 'FFFDF4FF',
    },
    {
      label: 'アカウント知識DB・DB、情報の取り扱いルール',
      defaultValue: '・初めての方でも不安なく一歩を踏み出せる丁寧な事前サポート\n・事実と異なる誇張や未確認情報は書かない',
      description: '投稿作成に使用する専門知識・強み・情報の取り扱いルール（空欄時はスキップ）',
      left: 'FFCCFBF1',
      mid: 'FFF0FDFA',
    },
    {
      label: '投稿テーマ・切り口',
      defaultValue: '・日々の小さな気づき\n・よくある失敗と対策\n・初心者向けの基本ポイント',
      description: '複数行・カンマ区切り時は毎回1項目ずつ自動順番ループ（空欄時はスキップ）',
      left: 'FFE0E7FF',
      mid: 'FFEEF2FF',
    },
    {
      label: 'Threads向け投稿設計',
      defaultValue: '1. 共感フック（1〜2行）\n2. 具体的な気づき・視点（2〜3行）\n3. スマホで読みやすい改行で150〜300文字目安',
      description: 'Threadsならではの構成・改行・冒頭フック設計（空欄時はスキップ）',
      left: 'FFDCFCE7',
      mid: 'FFF0FDF4',
    },
    {
      label: 'CTA（行動喚起）',
      defaultValue: '最後に押し付けにならない自然な一言で共感・保存・コメントを促す。',
      description: '返信・保存・プロフィール確認などの誘導指示（空欄時はスキップ）',
      left: 'FFE0F7FA',
      mid: 'FFF0FDFF',
    },
    {
      label: '今回のポスト条件・作成方針（自動選定）',
      defaultValue: '毎回、書き出しの切り口・具体例・締めくくりの表現を少しずつ変え、同じ表現の繰り返しを避けること。',
      description: '今回の作成条件・バリエーション方針（空欄時はスキップ）',
      left: 'FFF3E8FF',
      mid: 'FFFAF5FF',
    },
    {
      label: 'NGルール',
      defaultValue: '・AIらしい前置き（「はい、承知しました」等）は書かない\n・過度な煽り表現や断定表現・外部リンク誘導を避ける',
      description: '使ってはいけない言葉や禁止事項を設定します（空欄時はスキップ）',
      left: 'FFFFE4E6',
      mid: 'FFFFF1F2',
    },
    {
      label: '出力ルール',
      defaultValue: '前置き・説明・カギ括弧・マークダウン記号は一切付けず、そのままThreadsに投稿できる本文テキストのみを1件分出力してください。',
      description: 'そのまま投稿に使える出力形式ルール（空欄時はスキップ）',
      left: 'FFF1F5F9',
      mid: 'FFF8FAFC',
    },
  ];

  APIAI_PROMPT_ROWS.forEach((secDef, idx) => {
    const rNum = 2 + idx;
    const row = ws.getRow(rNum);
    const secVal = secDef.defaultValue;

    const cLbl = row.getCell(1);
    cLbl.value = secDef.label;
    cLbl.fill = solidFill(secDef.left);
    cLbl.font = secLabelFont;
    cLbl.border = gridThinBorder;
    cLbl.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };

    const cVal = row.getCell(2);
    cVal.value = secVal;
    cVal.fill = solidFill(secDef.mid);
    cVal.font = valNormalFont;
    cVal.border = gridThinBorder;
    cVal.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };

    const cDesc = row.getCell(3);
    cDesc.value = secDef.description;
    cDesc.fill = oddFill;
    cDesc.font = secDescFont;
    cDesc.border = gridThinBorder;
    cDesc.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };

    row.height = Math.max(
      44,
      estimateRowHeight(secVal, 48, 44, 180),
      estimateRowHeight(secDef.description, 40, 44, 120)
    );
  });
}

export function buildStandaloneApiAiWorkbook(account?: Partial<AccountInfo>): ExcelJS.Workbook {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Threads APIAI Manager';
  wb.created = new Date();

  // 1. アカウント設定
  const wsAcc = wb.addWorksheet('アカウント設定', {
    views: [{ state: 'frozen', ySplit: 2, showGridLines: true }],
    properties: { tabColor: { argb: 'FF0F766E' } },
  });
  populateApiAiWorksheet(wsAcc, account);

  // 2. AIプロンプト
  const wsPrompt = wb.addWorksheet('AIプロンプト', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
    properties: { tabColor: { argb: 'FF4C1D95' } },
  });
  populateAiPromptWorksheet(wsPrompt);

  // 3. 出力NGワード
  const wsNg = wb.addWorksheet('出力NGワード', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
    properties: { tabColor: { argb: 'FFB91C1C' } },
  });
  populateAiNgWordsWorksheet(wsNg, account?.aiNgWords);

  // 4. 自動削除設定
  const wsDel = wb.addWorksheet('自動削除設定', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
    properties: { tabColor: { argb: 'FFBE123C' } },
  });
  populateAutoDeleteWorksheet(wsDel, account?.autoDeleteConfig);

  // 5. ログ
  const wsLog = wb.addWorksheet('ログ', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
    properties: { tabColor: { argb: 'FF312E81' } },
  });
  populateApiLogWorksheet(wsLog);

  return wb;
}

export function populateApiLogWorksheet(ws: ExcelJS.Worksheet): void {
  ws.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
  ws.columns = [
    { width: 14 },
    { width: 28 },
    { width: 52 },
    { width: 28 },
    { width: 16 },
    { width: 38 },
    { width: 20 },
    { width: 20 },
  ];

  const aiTblIndigoHdr = solidFill('FF312E81');
  const idColFill = solidFill('FFF1F5F9');
  const oddFill = solidFill('FFFFFFFF');
  const evenFill = solidFill('FFF8FAFC');
  const greenFill = solidFill('FFDCFCE7');
  const amberFill = solidFill('FFFEF3C7');
  const redFill = solidFill('FFFEE2E2');

  const topPurpleBorder = thinBorder('FF312E81');
  const gridThinBorder = thinBorder('FFCBD5E1');
  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const idFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FF475569' } };
  const bodyFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF1E293B' } };
  const greenFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FF166534' } };
  const amberFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FF92400E' } };
  const redFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FF991B1B' } };

  const rHdr = ws.getRow(1);
  rHdr.height = 28;
  [
    'ID',
    '選択テーマ',
    '生成されたポスト文章',
    'Threads投稿ID / AIエンジン',
    'ステータス',
    '投稿完了日時 / パーマリンク',
    '削除予定時刻',
    '削除完了時刻',
  ].forEach((lbl, idx) => {
    const c = rHdr.getCell(idx + 1);
    c.value = lbl;
    c.fill = aiTblIndigoHdr;
    c.font = hdrFont;
    c.border = topPurpleBorder;
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  for (let rIdx = 2; rIdx <= 31; rIdx++) {
    const row = ws.getRow(rIdx);
    row.height = 24;
    const baseFill = rIdx % 2 === 0 ? oddFill : evenFill;
    for (let c = 1; c <= 8; c++) {
      const cell = row.getCell(c);
      cell.value = '';
      cell.border = gridThinBorder;
      cell.fill = c === 1 ? idColFill : baseFill;
      cell.font = c === 1 ? idFont : bodyFont;
      cell.alignment =
        c === 1 || c === 4 || c === 5 || c === 7 || c === 8
          ? { horizontal: 'center', vertical: 'middle', wrapText: true }
          : { horizontal: 'left', vertical: 'top', wrapText: true };
    }
  }

  ws.addConditionalFormatting({
    ref: 'E2:E1000',
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"投稿済"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"投稿済(API削除済)"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 3, formulae: ['"削除済"'], style: { fill: idColFill, font: idFont } },
      { type: 'cellIs', operator: 'equal', priority: 4, formulae: ['"指示待機"'], style: { fill: amberFill, font: amberFont } },
      { type: 'cellIs', operator: 'equal', priority: 5, formulae: ['"エラー"'], style: { fill: redFill, font: redFont } },
    ],
  });
}

export function populateAutoDeleteWorksheet(
  ws: ExcelJS.Worksheet,
  rawConfig?: Partial<AccountAutoDeleteConfig>
): void {
  const cfg = createDefaultAutoDeleteConfig(rawConfig);
  ws.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
  ws.columns = [
    { width: 24 },
    { width: 54 },
    { width: 22 },
    { width: 18 },
    { width: 18 },
    { width: 24 },
    { width: 20 },
  ];

  const headers = [
    '自動削除アクション',
    '対象説明',
    '自動削除(1=ON/0=OFF)',
    '削除までの最小時間',
    '削除までの最大時間',
    '1回の最大削除件数(0=全件)',
    '時間単位(分/秒/時間)',
  ];
  const hdrFills = [
    solidFill('FF2C4454'),
    solidFill('FF2C4454'),
    solidFill('FFA61C3C'),
    solidFill('FF0F766E'),
    solidFill('FF0F766E'),
    solidFill('FF0369A1'),
    solidFill('FFB45309'),
  ];
  const hdrBorder = thinBorder('FF1E293B');
  const dataBorder = thinBorder('FFCBD5E1');
  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const actionFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F172A' } };
  const descFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF334155' } };
  const onFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF166534' } };
  const offFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF991B1B' } };
  const numFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F766E' } };
  const unitFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF92400E' } };

  const r1 = ws.getRow(1);
  r1.height = 30;
  headers.forEach((lbl, idx) => {
    const cell = r1.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = hdrFills[idx];
    cell.font = hdrFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  const rowsData: Array<{ action: string; desc: string; rule: AutoDeleteRuleConfig }> = [
    {
      action: '固定ポスト自動削除',
      desc: '固定ポスト（基本・各テーマシート）投稿後の自動削除（※各行「削除時間」空欄時に適用／Muse左ペイン直接削除・トークン消費0）',
      rule: cfg.fixed,
    },
    {
      action: 'AIポスト自動削除',
      desc: 'AIポスト投稿後の自動削除（1=ONでAI生成投稿を左ペインThreadsから直接削除・Museトークン消費0）',
      rule: cfg.ai,
    },
  ];

  rowsData.forEach((item, idx) => {
    const r = ws.getRow(idx + 2);
    r.height = 34;
    const vals: (string | number)[] = [
      item.action,
      item.desc,
      item.rule.enabled ? 1 : 0,
      item.rule.minTime,
      item.rule.maxTime,
      item.rule.maxCountPerRun,
      item.rule.unit,
    ];
    vals.forEach((v, cIdx) => {
      const cell = r.getCell(cIdx + 1);
      cell.value = v;
      cell.border = dataBorder;
      if (cIdx === 0) {
        cell.fill = solidFill('FFF1F5F9');
        cell.font = actionFont;
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      } else if (cIdx === 1) {
        cell.fill = solidFill('FFFFFFFF');
        cell.font = descFont;
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      } else if (cIdx === 2) {
        cell.fill = item.rule.enabled ? solidFill('FFDCFCE7') : solidFill('FFFEE2E2');
        cell.font = item.rule.enabled ? onFont : offFont;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (cIdx >= 3 && cIdx <= 5) {
        cell.fill = solidFill('FFF0FDFA');
        cell.font = numFont;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else {
        cell.fill = solidFill('FFFEF3C7');
        cell.font = unitFont;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      }
    });
  });
}

export function populateAiNgWordsWorksheet(
  ws: ExcelJS.Worksheet,
  rawWords?: AiNgWordItem[]
): void {
  const items = rawWords && rawWords.length > 0 ? normalizeAiNgWords(rawWords) : DEFAULT_AI_NG_WORDS;
  ws.views = [{ state: 'frozen', ySplit: 1, showGridLines: true }];
  ws.columns = [{ width: 38 }, { width: 20 }, { width: 34 }];

  const hdrFill = solidFill('FF881337');
  const evenFill = solidFill('FFFFF1F2');
  const oddFill = solidFill('FFFFFFFF');
  const hdrBorder = thinBorder('FF4C0519');
  const dataBorder = thinBorder('FFE2E8F0');
  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const bodyFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF0F172A' } };
  const stateFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F172A' } };

  const headers = ['NG語句（AI出力に含まれたらスキップ）', '有効(1=ON/0=OFF)', 'メモ・備考'];
  const r1 = ws.getRow(1);
  r1.height = 28;
  headers.forEach((lbl, idx) => {
    const cell = r1.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = hdrFill;
    cell.font = hdrFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: idx === 1 ? 'center' : 'left', vertical: 'middle', wrapText: true };
  });

  const totalRows = Math.max(items.length + 5, 20);
  for (let i = 0; i < totalRows; i++) {
    const item = i < items.length ? items[i] : null;
    const rNum = i + 2;
    const row = ws.getRow(rNum);
    row.height = 24;
    const rowFill = rNum % 2 === 1 ? evenFill : oddFill;
    const vals = item ? [item.phrase, formatOnOffLabel(item.enabled), item.memo] : ['', '', ''];
    vals.forEach((v, cIdx) => {
      const cell = row.getCell(cIdx + 1);
      cell.value = v;
      cell.fill = rowFill;
      cell.border = dataBorder;
      cell.font = cIdx === 1 && item ? stateFont : bodyFont;
      cell.alignment = { horizontal: cIdx === 1 ? 'center' : 'left', vertical: 'middle', wrapText: true };
    });
  }
}

export function populateDetectionSettingsWorksheet(
  ws: ExcelJS.Worksheet,
  rawCfg?: Partial<DetectionSettingsConfig>
): void {
  const cfg = normalizeDetectionSettings(rawCfg);
  ws.views = [{ state: 'frozen', ySplit: 2, showGridLines: true }];
  ws.columns = [{ width: 32 }, { width: 22 }, { width: 96 }];

  ws.mergeCells('A1:C1');
  const r1 = ws.getRow(1);
  r1.height = 26;
  const bannerFill = solidFill('FF1E1B4B');
  const valHdrFill = solidFill('FF312E81');
  const labelFill = solidFill('FFEDE9FE');
  const whiteFill = solidFill('FFFFFFFF');
  const hdrBorder = thinBorder('FF1E1B4B');
  const dataBorder = thinBorder('FFCBD5E1');
  const bannerFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const boldDarkFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F172A' } };
  const descFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF334155' } };

  r1.getCell(1).value = '【検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）】';
  for (let c = 1; c <= 3; c++) {
    const cell = r1.getCell(c);
    cell.fill = bannerFill;
    cell.font = bannerFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: 'left', vertical: 'middle' };
  }

  const r2 = ws.getRow(2);
  r2.height = 24;
  const hTitles = ['検知対策項目', '設定値 (1=ON/0=OFF)', '機能の説明・動作仕様'];
  hTitles.forEach((lbl, idx) => {
    const cell = r2.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = idx === 1 ? valHdrFill : bannerFill;
    cell.font = hdrFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: idx === 1 ? 'right' : 'left', vertical: 'middle', wrapText: true };
  });

  DETECTION_SETTING_DEFS.forEach((def, idx) => {
    const row = ws.getRow(idx + 3);
    row.height = 42;
    const isEnabled = cfg[def.key];

    const c1 = row.getCell(1);
    c1.value = def.excelLabel;
    c1.fill = labelFill;
    c1.font = boldDarkFont;
    c1.border = dataBorder;
    c1.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

    const c2 = row.getCell(2);
    c2.value = formatOnOffLabel(isEnabled);
    c2.fill = whiteFill;
    c2.font = boldDarkFont;
    c2.border = dataBorder;
    c2.alignment = { horizontal: 'right', vertical: 'middle' };

    const c3 = row.getCell(3);
    c3.value = def.description;
    c3.fill = whiteFill;
    c3.font = descFont;
    c3.border = dataBorder;
    c3.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  });
}

export function populateRetrySkipWorksheet(
  ws: ExcelJS.Worksheet,
  rawCfg?: Partial<RetrySkipSettingsConfig>
): void {
  const cfg = normalizeRetrySkipSettings(rawCfg);
  ws.views = [{ state: 'frozen', ySplit: 2, showGridLines: true }];
  ws.columns = [{ width: 36 }, { width: 18 }, { width: 96 }];

  ws.mergeCells('A1:C1');
  const r1 = ws.getRow(1);
  r1.height = 26;
  const bannerFill = solidFill('FF7C2D12');
  const valHdrFill = solidFill('FFB45309');
  const amberLabelFill = solidFill('FFFEF3C7');
  const pinkLabelFill = solidFill('FFFFE4E6');
  const whiteFill = solidFill('FFFFFFFF');
  const hdrBorder = thinBorder('FF7C2D12');
  const dataBorder = thinBorder('FFCBD5E1');
  const bannerFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const boldDarkFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F172A' } };
  const descFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF334155' } };

  r1.getCell(1).value = '【AI生成・スキップ時動作設定（再試行回数・スキップ時待機時間・DB登録）】';
  for (let c = 1; c <= 3; c++) {
    const cell = r1.getCell(c);
    cell.fill = bannerFill;
    cell.font = bannerFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: 'left', vertical: 'middle' };
  }

  const r2 = ws.getRow(2);
  r2.height = 24;
  const hTitles = ['スキップ・再試行項目', '設定値', '機能の説明・動作仕様'];
  hTitles.forEach((lbl, idx) => {
    const cell = r2.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = idx === 1 ? valHdrFill : bannerFill;
    cell.font = hdrFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: idx === 1 ? 'right' : 'left', vertical: 'middle', wrapText: true };
  });

  RETRY_SKIP_SETTING_DEFS.forEach((def, idx) => {
    const row = ws.getRow(idx + 3);
    row.height = 40;
    const rawVal = cfg[def.key];

    const c1 = row.getCell(1);
    c1.value = def.excelLabel;
    c1.fill = def.highlightPink ? pinkLabelFill : amberLabelFill;
    c1.font = boldDarkFont;
    c1.border = dataBorder;
    c1.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

    const c2 = row.getCell(2);
    if (def.valueType === 'bool') {
      c2.value = formatOnOffLabel(Boolean(rawVal));
    } else if (def.valueType === 'int') {
      c2.value = Math.max(1, Math.floor(Number(rawVal) || 3));
    } else {
      const fVal = Number(rawVal) || 0;
      c2.value = Number.isInteger(fVal) ? fVal : Math.round(fVal * 100) / 100;
    }
    c2.fill = whiteFill;
    c2.font = boldDarkFont;
    c2.border = dataBorder;
    c2.alignment = { horizontal: 'right', vertical: 'middle' };

    const c3 = row.getCell(3);
    c3.value = def.description;
    c3.fill = whiteFill;
    c3.font = descFont;
    c3.border = dataBorder;
    c3.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  });
}

export function populateAiPostWorksheet(
  aiWs: ExcelJS.Worksheet,
  rawAiConfig?: Partial<AiPostConfig>,
  rawAiHistory?: AiPostHistoryItem[]
): void {
  const aiCfg = createDefaultAiPostConfig(rawAiConfig);
  const aiSections = createDefaultAiPromptSections(aiCfg.promptSections);

  aiWs.views = [{ state: 'frozen', ySplit: 8, showGridLines: true }];
  aiWs.columns = [
    { width: 24 },
    { width: 28 },
    { width: 34 },
    { width: 26 },
    { width: 44 },
  ];

  const idColFill = solidFill('FFF1F5F9');
  const oddFill = solidFill('FFFFFFFF');
  const evenFill = solidFill('FFF8FAFC');
  const greenFill = solidFill('FFDCFCE7');
  const amberFill = solidFill('FFFEF3C7');
  const redFill = solidFill('FFFEE2E2');

  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const bodyFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF0F172A' } };
  const idFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF475569' } };
  const greenFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF166534' } };
  const amberFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF92400E' } };
  const redFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF991B1B' } };

  const aiTopPurpleHdr = solidFill('FF432889');
  const aiMidNavyHdr = solidFill('FF231F5E');
  const aiTblIndigoHdr = solidFill('FF312E81');
  const aiTopValFill = solidFill('FFEDE9FE');
  const aiMidValFill = solidFill('FFFFFFFF');
  const aiDashedFill = solidFill('FFFAF9FF');

  const topPurpleBorder = thinBorder('FF312E81');
  const gridThinBorder = thinBorder('FFCBD5E1');
  const dashedSide: Partial<ExcelJS.Border> = { style: 'dashed', color: { argb: 'FF94A3B8' } };

  const valPurpleFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF4338CA' } };
  const valMemoFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF4338CA' } };
  const valNavyFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF312E81' } };
  const valNormalFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF0F172A' } };
  const secLabelFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F172A' } };
  const secDescFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF475569' } };
  const guideBannerFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FF312E81' } };

  // Row 1: 上段5項目ヘッダー (実行時間 / 曜日 / ポスト間隔 / 有効/無効 / メモ)
  const row1Headers = ['実行時間', '曜日', 'ポスト間隔', '有効/無効', 'メモ'];
  const ar1 = aiWs.getRow(1);
  ar1.height = 28;
  row1Headers.forEach((lbl, idx) => {
    const cell = ar1.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = aiTopPurpleHdr;
    cell.font = hdrFont;
    cell.border = topPurpleBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  // Row 2: 上段5項目設定値
  const row2Vals = [
    aiCfg.activeHours || '0:00-0:00',
    aiCfg.weekdays || '毎日',
    aiCfg.intervalStr || '120〜360分',
    aiCfg.enabled ? '有効' : '無効',
    aiCfg.memo || '',
  ];
  const ar2 = aiWs.getRow(2);
  ar2.height = 38;
  row2Vals.forEach((val, idx) => {
    const cell = ar2.getCell(idx + 1);
    cell.value = val;
    cell.border = gridThinBorder;
    if (idx <= 2) cell.numFmt = '@';
    if (idx === 3) {
      cell.fill = aiCfg.enabled ? greenFill : redFill;
      cell.font = aiCfg.enabled ? greenFont : redFont;
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    } else if (idx === 4) {
      cell.fill = aiTopValFill;
      cell.font = valMemoFont;
      cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    } else {
      cell.fill = aiTopValFill;
      cell.font = valPurpleFont;
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
  });

  // Row 3: 中段5項目ヘッダー (AIエンジン / AIモデル名 / AIフォールバック候補 / AI専用ウィンドウ連携 / AI APIキー・接続URL)
  const row3Headers = [
    'AIエンジン',
    'AIモデル名(空欄=既定モデル自動)',
    'AIフォールバック候補(空欄=自動切替/off=切替なし)',
    'AI専用ウィンドウ連携(1=ON/0=OFF)',
    'AI APIキー / 接続URL',
  ];
  const ar3 = aiWs.getRow(3);
  ar3.height = 32;
  row3Headers.forEach((lbl, idx) => {
    const cell = ar3.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = aiMidNavyHdr;
    cell.font = hdrFont;
    cell.border = topPurpleBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    if (lbl === 'AIエンジン') {
      cell.note = `使用可能エンジン(19種):\n${AI_ENGINES_META.map((m) => m.id).join(' / ')}\n\n※カンマ「,」区切りで複数指定可（例: duckai, gemini, venice）\n失敗時はログイン不要サイト優先で次のAIへ自動切替します。`;
    } else if (lbl.startsWith('AIモデル名')) {
      cell.note = '空欄時は選択エンジンの既定モデルを自動使用。\nカンマ「,」区切りで複数指定可（例: llama-3.3-70b-versatile, gemini-2.5-flash または groq:モデル名, gemini:モデル名）';
    } else if (lbl.startsWith('AIフォールバック候補')) {
      cell.note = '空欄: 失敗時に他の利用可能エンジン(ログイン不要優先→全19種)へ自動切替\noff: 追加自動切替なし\nカンマ区切り指定可: 例 duckai, gemini, venice';
    } else if (lbl.startsWith('AI専用ウィンドウ連携')) {
      cell.note = '1: 固定AI専用Window(chrome_profiles/_ai_window)を自動連携\n0: API/接続URLのみで実行 (ブラウザAIウィンドウは使わない)';
    } else if (lbl.startsWith('AI APIキー')) {
      cell.note = 'カンマ「,」区切りで複数APIキー/接続URLを指定可:\n例: gsk_xxx, AIzaSy..., http://127.0.0.1:11434\n個別指定例: groq:gsk_xxx, gemini:AIzaSy...';
    }
  });

  // Row 4: 中段5項目設定値
  const row4Vals = [
    normalizeAiEngineList(aiCfg.engine || 'duckai'),
    aiCfg.modelName || '',
    aiCfg.fallbackCandidates || '',
    aiCfg.aiWindowSync ? '1' : '0',
    aiCfg.apiKeyOrUrl || '',
  ];
  const ar4 = aiWs.getRow(4);
  ar4.height = 32;
  row4Vals.forEach((val, idx) => {
    const cell = ar4.getCell(idx + 1);
    cell.value = val;
    cell.border = gridThinBorder;
    cell.fill = aiMidValFill;
    if (idx === 3) cell.numFmt = '@';
    if (idx === 0) {
      cell.font = valNavyFont;
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    } else if (idx === 4) {
      cell.font = valNormalFont;
      cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    } else {
      cell.font = valNormalFont;
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
  });

  // Row 5-6: 全19種エンジン＆カンマ複数指定 破線枠ガイド帯
  aiWs.mergeCells('A5:E5');
  aiWs.mergeCells('A6:E6');
  const ar5 = aiWs.getRow(5);
  const ar6 = aiWs.getRow(6);
  ar5.height = 24;
  ar6.height = 22;
  ar5.getCell(1).value =
    '【ログイン不要(優先7種): duckai / gemini / venice / plai / deepai / copilot / pollinations】 ｜ 【API・その他(13種): groq / gemini / chatgpt / grok / claude / perplexity / deepseek / qwen / mistral / openrouter / ollama / lmstudio / chrome_builtin】';
  ar6.getCell(1).value =
    '【カンマ(,)複数指定・自動切替】例) エンジン: duckai, gemini, venice ／ 失敗時はログイン不要優先で自動切替（モデル・APIも「,」複数指定可）';
  for (let c = 1; c <= 5; c++) {
    const c5 = ar5.getCell(c);
    c5.fill = aiDashedFill;
    c5.font = guideBannerFont;
    c5.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    c5.border = {
      top: dashedSide,
      left: c === 1 ? dashedSide : undefined,
      right: c === 5 ? dashedSide : undefined,
    };

    const c6 = ar6.getCell(c);
    c6.fill = aiDashedFill;
    c6.font = { name: FONT_NAME, size: 9, bold: false, color: { argb: 'FF312E81' } };
    c6.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    c6.border = {
      bottom: dashedSide,
      left: c === 1 ? dashedSide : undefined,
      right: c === 5 ? dashedSide : undefined,
    };
  }

  // Row 7: Threads投稿時設定（コミュニティまたはトピック）
  aiWs.mergeCells('B7:C7');
  aiWs.mergeCells('D7:E7');
  const ar7 = aiWs.getRow(7);
  ar7.height = 30;
  const cTpLbl = ar7.getCell(1);
  cTpLbl.value = 'コミュニティまたはトピック';
  cTpLbl.fill = solidFill('FF0F766E');
  cTpLbl.font = hdrFont;
  cTpLbl.border = gridThinBorder;
  cTpLbl.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

  const cTpVal = ar7.getCell(2);
  cTpVal.value = aiCfg.topic || '';
  cTpVal.font = valNormalFont;
  cTpVal.numFmt = '@';
  cTpVal.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  for (let c = 2; c <= 3; c++) {
    ar7.getCell(c).fill = solidFill('FFF0FDFA');
    ar7.getCell(c).border = gridThinBorder;
  }

  const cTpDesc = ar7.getCell(4);
  cTpDesc.value = 'Threads投稿時にアカウント名横へ自動設定（複数時は「,」区切りで順番切替／空欄時は設定なし）';
  cTpDesc.font = secDescFont;
  cTpDesc.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  for (let c = 4; c <= 5; c++) {
    ar7.getCell(c).fill = solidFill('FFFFFFFF');
    ar7.getCell(c).border = gridThinBorder;
  }

  // Row 8: 構造化プロンプト見出し (A8 | B8:C8 | D8:E8)
  aiWs.mergeCells('B8:C8');
  aiWs.mergeCells('D8:E8');
  const ar8 = aiWs.getRow(8);
  ar8.height = 26;
  const r8Items: Array<{ col: number; text: string }> = [
    { col: 1, text: 'プロンプト項目 (AI送信順)' },
    { col: 2, text: 'AIへ送る設定内容 (ここを編集)' },
    { col: 4, text: '各項目の説明' },
  ];
  r8Items.forEach((it) => {
    const c = ar8.getCell(it.col);
    c.value = it.text;
    c.font = hdrFont;
    c.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  });
  for (let c = 1; c <= 5; c++) {
    ar8.getCell(c).fill = aiTblIndigoHdr;
    ar8.getCell(c).border = topPurpleBorder;
  }

  // Rows 9-22: 14項目プロンプトテーブル (00 導入文 〜 13 出力ルール / AI送信順)
  const sectionPalette: Array<{ left: string; mid: string }> = [
    { left: 'FFFFEDD5', mid: 'FFFFF7ED' }, // 00 導入文
    { left: 'FFEDE9FE', mid: 'FFF5F3FF' }, // 01 あなたの役割
    { left: 'FFE0EAFF', mid: 'FFF5F8FF' }, // 02 キャラ設定
    { left: 'FFE0F2FE', mid: 'FFF0F9FF' }, // 03 ターゲット層
    { left: 'FFFAE8FF', mid: 'FFFDF4FF' }, // 04 ポストの目的
    { left: 'FFCCFBF1', mid: 'FFF0FDFA' }, // 05 アカウント知識DB
    { left: 'FFE0E7FF', mid: 'FFEEF2FF' }, // 06 投稿テーマ（切り口）
    { left: 'FFDCFCE7', mid: 'FFF0FDF4' }, // 07 具体的なCTA（行動喚起）
    { left: 'FFFEF3C7', mid: 'FFFFFBEB' }, // 08 口調・文体ルール
    { left: 'FFE0F7FA', mid: 'FFF0FDFF' }, // 09 今回のポスト条件・依頼内容
    { left: 'FFEDE9FE', mid: 'FFF5F3FF' }, // 10 ポスト作成指示
    { left: 'FFF3E8FF', mid: 'FFFAF5FF' }, // 11 作成方針（自動選定）
    { left: 'FFFFE4E6', mid: 'FFFFF1F2' }, // 12 NGルール
    { left: 'FFF1F5F9', mid: 'FFF8FAFC' }, // 13 出力ルール
  ];

  AI_PROMPT_SECTION_META.forEach((secDef, idx) => {
    const rNum = 9 + idx;
    const row = aiWs.getRow(rNum);
    aiWs.mergeCells(`B${rNum}:C${rNum}`);
    aiWs.mergeCells(`D${rNum}:E${rNum}`);

    const pal = sectionPalette[idx] || sectionPalette[0];
    const secVal = aiSections[secDef.key] ?? secDef.defaultValue;

    const cLbl = row.getCell(1);
    cLbl.value = secDef.label;
    cLbl.fill = solidFill(pal.left);
    cLbl.font = secLabelFont;
    cLbl.border = gridThinBorder;
    cLbl.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };

    const cVal = row.getCell(2);
    cVal.value = secVal;
    cVal.font = valNormalFont;
    cVal.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };
    for (let c = 2; c <= 3; c++) {
      row.getCell(c).fill = solidFill(pal.mid);
      row.getCell(c).border = gridThinBorder;
    }

    const cDesc = row.getCell(4);
    cDesc.value = secDef.description;
    cDesc.font = secDescFont;
    cDesc.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };
    for (let c = 4; c <= 5; c++) {
      row.getCell(c).fill = solidFill('FFFFFFFF');
      row.getCell(c).border = gridThinBorder;
    }

    row.height = Math.max(
      44,
      estimateRowHeight(secVal, 42, 44, 180),
      estimateRowHeight(secDef.description, 44, 44, 120)
    );
  });

  // Row 23 spacer & Row 24+: AI生成ポスト履歴ログ（過去互換・実績記録用）
  const spacerRowNum = 9 + AI_PROMPT_SECTION_META.length;
  const histHdrRowNum = spacerRowNum + 1;
  const histStartRowNum = histHdrRowNum + 1;
  aiWs.getRow(spacerRowNum).height = 12;
  const histHdrs = ['ID', '生成されたポスト文章', '使用AIエンジン', 'ステータス', '投稿完了日時 / エラー'];
  const arHistHdr = aiWs.getRow(histHdrRowNum);
  arHistHdr.height = 24;
  histHdrs.forEach((lbl, idx) => {
    const c = arHistHdr.getCell(idx + 1);
    c.value = lbl;
    c.fill = aiTblIndigoHdr;
    c.font = hdrFont;
    c.border = topPurpleBorder;
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  const historyRows: AiPostHistoryItem[] = [...(rawAiHistory || [])];
  const histEndRow = Math.max(histHdrRowNum + historyRows.length + 10, histStartRowNum + 14);
  for (let rIdx = histStartRowNum; rIdx <= histEndRow; rIdx++) {
    const hIdx = rIdx - histStartRowNum;
    const item = hIdx < historyRows.length ? historyRows[hIdx] : null;
    const row = aiWs.getRow(rIdx);
    const baseFill = rIdx % 2 === 0 ? oddFill : evenFill;
    const vals: (string | number)[] = item
      ? [
          item.id ?? hIdx + 1,
          item.generatedText || item.prompt || '',
          item.engineUsed || '',
          item.status || '指示待機',
          [item.postedAt, item.deleteAfter ? `削除:${item.deleteAfter}` : '', item.errorMessage].filter(Boolean).join(' / '),
        ]
      : ['', '', '', '', ''];
    for (let c = 1; c <= 5; c++) {
      const cell = row.getCell(c);
      cell.value = vals[c - 1];
      cell.border = gridThinBorder;
      cell.alignment = c === 1 || c === 3 || c === 4
        ? { horizontal: 'center', vertical: 'middle', wrapText: true }
        : { horizontal: 'left', vertical: 'top', wrapText: true };
      if (c === 4 && vals[3]) {
        const st = String(vals[3]);
        if (st.includes('完了') || st.includes('削除')) {
          cell.fill = greenFill; cell.font = greenFont;
        } else if (st.includes('エラー')) {
          cell.fill = redFill; cell.font = redFont;
        } else {
          cell.fill = amberFill; cell.font = amberFont;
        }
      } else if (c === 1) {
        cell.fill = idColFill; cell.font = idFont;
      } else {
        cell.fill = baseFill; cell.font = bodyFont;
      }
    }
    row.height = item ? estimateRowHeight(String(vals[1] || ''), 36, 28, 110) : 22;
  }

  aiWs.addConditionalFormatting({
    ref: 'D2',
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"有効"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"無効"'], style: { fill: redFill, font: redFont } },
    ],
  });
  aiWs.addConditionalFormatting({
    ref: `D${histStartRowNum}:D300`,
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"投稿完了"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"投稿完了(削除済)"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 3, formulae: ['"指示待機"'], style: { fill: amberFill, font: amberFont } },
      { type: 'cellIs', operator: 'equal', priority: 4, formulae: ['"エラー"'], style: { fill: redFill, font: redFont } },
    ],
  });
}

/**
 * Exports current account and post data into styled .xlsx format
 */
export async function exportAccountWorkbook(
  account: AccountInfo,
  posts: PostItem[],
  dailySlots?: DailyGreetingSlot[]
): Promise<void> {
  const wb = await buildStyledAccountWorkbook(account, posts, dailySlots);
  const buffer = await wb.xlsx.writeBuffer();
  triggerBrowserExcelDownload(buffer as ArrayBuffer, `${account.id}.xlsx`);
}

/**
 * Builds styled .xlsx bytes (Uint8Array) for bundling inside a ZIP archive
 */
export async function buildAccountWorkbookBytes(
  account: AccountInfo,
  posts: PostItem[],
  dailySlots?: DailyGreetingSlot[]
): Promise<Uint8Array> {
  const wb = await buildStyledAccountWorkbook(account, posts, dailySlots);
  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

/**
 * Exports all accounts list to styled アカウント情報.xlsx
 */
export async function exportAccountsConfigWorkbook(accounts: AccountInfo[]): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Threads AutoPoster';
  const ws = wb.addWorksheet('アカウント設定', {
    views: [{ state: 'frozen', ySplit: 1, showGridLines: true }],
  });

  ws.columns = [
    { width: 20 },
    { width: 22 },
    { width: 45 },
    { width: 14 },
    { width: 34 },
    { width: 34 },
  ];

  const hdrFill = solidFill('FF1E293B');
  const oddFill = solidFill('FFFFFFFF');
  const evenFill = solidFill('FFF8FAFC');
  const greenFill = solidFill('FFDCFCE7');
  const redFill = solidFill('FFFEE2E2');
  const hdrBorder = thinBorder('FF334155');
  const dataBorder = thinBorder('FFCBD5E1');
  const hdrFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  const bodyFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: false, color: { argb: 'FF0F172A' } };
  const greenFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF166534' } };
  const redFont: Partial<ExcelJS.Font> = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF991B1B' } };

  const headers = ['アカウントID', 'パスワード', 'sessionid', '有効/無効', '備考', 'プロキシ'];
  const r1 = ws.getRow(1);
  r1.height = 28;
  headers.forEach((lbl, idx) => {
    const cell = r1.getCell(idx + 1);
    cell.value = lbl;
    cell.fill = hdrFill;
    cell.font = hdrFont;
    cell.border = hdrBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    if (lbl === 'プロキシ') {
      cell.note = '【任意・Hyonix/別VPS移行ロック対策】\n例: http://user:pass@ip:port / socks5://user:pass@ip:port / ip:port:user:pass / ip:port\n別VPSへ移行する際、住宅IP等の固定プロキシを設定するとIP変更による電話番号確認を強力に防止します。';
    }
  });

  const endRow = Math.max(1 + accounts.length + 30, 80);
  for (let rIdx = 2; rIdx <= endRow; rIdx++) {
    const aIdx = rIdx - 2;
    const acc = aIdx < accounts.length ? accounts[aIdx] : null;
    const row = ws.getRow(rIdx);
    const baseFill = rIdx % 2 === 0 ? evenFill : oddFill;
    const vals = acc
      ? [
          acc.id,
          acc.password || '',
          acc.authToken || '',
          acc.enabled !== false ? '有効' : '無効',
          acc.notes || '',
          acc.proxy || '',
        ]
      : ['', '', '', '', '', ''];

    for (let c = 1; c <= 6; c++) {
      const cell = row.getCell(c);
      cell.value = vals[c - 1];
      cell.border = dataBorder;
      cell.alignment = { horizontal: c === 4 ? 'center' : 'left', vertical: 'middle', wrapText: true };
      if (c === 4 && vals[3]) {
        const isOff = vals[3] === '無効';
        cell.fill = isOff ? redFill : greenFill;
        cell.font = isOff ? redFont : greenFont;
      } else {
        cell.fill = baseFill;
        cell.font = bodyFont;
      }
    }
    row.height = acc ? 26 : 22;
  }

  ws.addConditionalFormatting({
    ref: `D2:D${Math.max(endRow + 100, 300)}`,
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"有効"'], style: { fill: greenFill, font: greenFont } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"無効"'], style: { fill: redFill, font: redFont } },
    ],
  });

  const buffer = await wb.xlsx.writeBuffer();
  triggerBrowserExcelDownload(buffer as ArrayBuffer, 'アカウント情報.xlsx');
}

/**
 * Parses uploaded Excel workbook and extracts accounts, posts, or settings
 */
export async function parseExcelFile(
  file: File
): Promise<{
  accounts?: Partial<AccountInfo>[];
  posts?: PostItem[];
  dailySlots?: DailyGreetingSlot[];
  settings?: Partial<AccountInfo>;
  aiPostConfig?: AiPostConfig;
  aiPostHistory?: AiPostHistoryItem[];
  autoDeleteConfig?: AccountAutoDeleteConfig;
  detectionSettings?: DetectionSettingsConfig;
  retrySkipSettings?: RetrySkipSettingsConfig;
  aiNgWords?: AiNgWordItem[];
  fileName: string;
}> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: 'array' });
        const result: {
          accounts?: Partial<AccountInfo>[];
          posts?: PostItem[];
          dailySlots?: DailyGreetingSlot[];
          settings?: Partial<AccountInfo>;
          aiPostConfig?: AiPostConfig;
          aiPostHistory?: AiPostHistoryItem[];
          autoDeleteConfig?: AccountAutoDeleteConfig;
          detectionSettings?: DetectionSettingsConfig;
          retrySkipSettings?: RetrySkipSettingsConfig;
          aiNgWords?: AiNgWordItem[];
          fileName: string;
        } = { fileName: file.name };

        // Check if this is an account config file
        const accountSheet = wb.SheetNames.find(
          (name) => name.includes('アカウント') || name.toLowerCase().includes('account')
        ) || (wb.SheetNames.length === 1 && file.name.includes('アカウント') ? wb.SheetNames[0] : null);

        if (accountSheet) {
          const ws = wb.Sheets[accountSheet];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
          if (rawRows.length > 0) {
            let headerIdx = 0;
            for (let i = 0; i < Math.min(10, rawRows.length); i++) {
              const rowStr = (rawRows[i] || []).join(' ');
              if (rowStr.includes('アカウントID') || rowStr.includes('アカウント名') || rowStr.includes('パスワード') || rowStr.includes('sessionid')) {
                headerIdx = i;
                break;
              }
            }
            const headers = (rawRows[headerIdx] || []).map((h) => String(h || '').trim());
            const accIdCol = headers.findIndex((h) => h.includes('アカウントID') || h.includes('アカウント名') || h === 'アカウント' || h === 'ID');
            const passCol = headers.findIndex((h) => h.includes('パスワード') || h.toLowerCase().includes('password') || h.toLowerCase() === 'pw');
            const sessionCol = headers.findIndex((h) => h.toLowerCase().includes('sessionid') || h.includes('auth_token') || h.includes('トークン'));
            const enabledCol = headers.findIndex((h) => h.includes('有効') || h.includes('ステータス') || h.includes('状態'));
            const notesCol = headers.findIndex((h) => h.includes('備考') || h.includes('note'));
            const proxyCol = headers.findIndex((h) => h.includes('プロキシ') || h.toLowerCase().includes('proxy'));

            const getCell = (row: any[], idx: number) =>
              idx !== -1 && row[idx] !== undefined && row[idx] !== null ? String(row[idx]).trim() : '';

            const parsedAccounts: Partial<AccountInfo>[] = [];
            for (let r = headerIdx + 1; r < rawRows.length; r++) {
              const row = rawRows[r];
              if (!row || !row[accIdCol]) continue;
              const accId = String(row[accIdCol]).trim().replace(/^@/, '');
              if (!accId) continue;
              const passVal = getCell(row, passCol);
              const tokenVal = getCell(row, sessionCol);
              const statusStr = getCell(row, enabledCol) || '有効';
              const isEnabled = !['無効', '停止', 'off', 'OFF', '0', 'false', '停止 (要電話番号認証)'].includes(statusStr);
              const proxyVal = getCell(row, proxyCol);

              parsedAccounts.push({
                id: accId,
                password: passVal,
                authToken: tokenVal,
                userId: extractUserIdFromToken(tokenVal) || accId,
                // プロファイル名はアカウントIDで自動生成 (chrome_profiles/<アカウントID>)
                profileDir: `chrome_profiles/${accId}`,
                enabled: isEnabled,
                notes: getCell(row, notesCol),
                proxy: proxyVal || undefined,
              });
            }
            if (parsedAccounts.length > 0) {
              result.accounts = parsedAccounts;
            }
          }
        }

        // Also check for standalone アカウント設計 sheet inside <account>.xlsx
        const designSheetName = wb.SheetNames.find((name) => name.includes('設計'));
        if (designSheetName) {
          const ws = wb.Sheets[designSheetName];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
          const parsedDesign: AccountDesignProfile = {};
          for (const row of rawRows) {
            if (!row || row.length < 2) continue;
            const k = String(row[0] || '').trim();
            const v = String(row[1] || '').trim();
            if (!k || !v) continue;
            if (k.includes('ジャンル')) parsedDesign.genre = v;
            else if (k.includes('ターゲット')) parsedDesign.target = v;
            else if (k.includes('口調')) parsedDesign.tone = normalizeTone(v);
            else if (k.includes('悩み')) parsedDesign.painPoint = v;
            else if (k.includes('強み') || k.includes('ポイント')) parsedDesign.benefitPoints = v;
            else if (k.includes('誘導文') || k.includes('CTA')) parsedDesign.cta = v;
            else if (k.includes('URL')) parsedDesign.url = v;
            else if (k.includes('トピック')) parsedDesign.topic = v;
            else if (k.includes('スタイル')) parsedDesign.imageStyle = normalizeImageStyle(v);
          }
          if (Object.keys(parsedDesign).length > 0) {
            result.settings = { ...(result.settings || {}), design: parsedDesign };
          }
        }

        // Check for テーマ別投稿シート群 (および互換用の旧「投稿リスト」シート)
        const allParsedPosts: PostItem[] = [];
        for (const sName of wb.SheetNames) {
          const ws = wb.Sheets[sName];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
          if (isSystemSheetName(sName, rawRows)) continue;
          if (!rawRows || rawRows.length < 2) continue;

          let hdrIdx = -1;
          for (let r = 0; r < Math.min(15, rawRows.length); r++) {
            const cellsNorm = (rawRows[r] || []).map((c) =>
              String(c ?? '').trim().toLowerCase().replace(/[\s　_\-:=]+/g, '')
            );
            if (cellsNorm.some((c) => ['ポスト文章', '投稿本文', 'ツイート文章', 'posttext', '投稿文章', 'ポスト本文', 'ポスト内容', '投稿内容', '本文'].some((k) => c.includes(k)))) {
              hdrIdx = r;
              break;
            }
          }
          if (hdrIdx === -1) continue;

          // シート上部のテーマメタ設定（実行時間・曜日・ポスト間隔・投稿モードなど）を読み取り
          let sheetTimeSlot = '';
          let sheetWeekdays = '';
          let sheetIntervalStr = '';
          let sheetMode: 0 | 1 | undefined = undefined;
          const metaRows = rawRows.slice(0, hdrIdx);
          for (let mr = 0; mr < metaRows.length; mr++) {
            const mRow = metaRows[mr] || [];
            for (let mc = 0; mc < mRow.length; mc++) {
              const lbl = String(mRow[mc] ?? '').trim();
              if (!lbl || lbl.length > 20) continue;
              const below = mr + 1 < metaRows.length && metaRows[mr + 1] ? String(metaRows[mr + 1][mc] ?? '').trim() : '';
              const right = mc + 1 < mRow.length ? String(mRow[mc + 1] ?? '').trim() : '';
              const cand = below || right;
              if (!cand || cand.startsWith('(') || cand.startsWith('（') || cand.startsWith('※')) continue;

              if (!sheetTimeSlot && (lbl.includes('実行時間') || lbl.includes('時間帯')) && !lbl.includes('完了') && !lbl.includes('最終')) {
                sheetTimeSlot = cand;
              } else if (!sheetWeekdays && lbl.includes('曜日')) {
                sheetWeekdays = cand;
              } else if (!sheetIntervalStr && (lbl.includes('ツイート間隔') || lbl.includes('ポスト間隔') || lbl.includes('投稿間隔') || lbl === '間隔')) {
                sheetIntervalStr = cand;
              } else if (sheetMode === undefined && (lbl.includes('投稿モード') || lbl.includes('モード') || lbl.toLowerCase() === 'mode')) {
                const cl = cand.normalize('NFKC').trim().toLowerCase();
                if (cl.startsWith('0') || cand.includes('順番') || (cand.includes('上') && cand.includes('順')) || cl === 'sequential') {
                  sheetMode = 0;
                } else if (cl.startsWith('1') || cand.includes('ランダム') || cl === 'random') {
                  sheetMode = 1;
                }
              }
            }
          }

          const headers = (rawRows[hdrIdx] || []).map((h) => String(h || '').trim());
          const idCol = headers.findIndex((h) => h.toUpperCase() === 'ID');
          const themeCol = headers.findIndex((h) => h.includes('テーマ') && !h.includes('配色'));
          const textCol = headers.findIndex((h) => h.includes('ポスト文章') || h.includes('投稿本文') || h.includes('ツイート文章') || h.includes('ポスト内容') || h.includes('投稿内容') || h.includes('本文'));
          const topicCol = headers.findIndex((h) => (h.includes('トピック') || h.includes('コミュニティ')) && !h.includes('適用'));
          const imgCol = headers.findIndex((h) => h.includes('画像') || h.toLowerCase().includes('image'));
          const slotCol = headers.findIndex((h) => (h.includes('投稿時間') || h.includes('投稿時刻') || h.includes('実行時間') || h.includes('時間帯')) && !h.includes('完了') && !h.includes('最終') && !h.includes('削除'));
          const wdCol = headers.findIndex((h) => h.includes('曜日') || h.toLowerCase().includes('weekday'));
          const delCol = headers.findIndex((h) => (h.includes('削除時間') || h.includes('自動削除') || h.includes('削除タイマー') || h.includes('削除まで') || h.toLowerCase().includes('deleteafter')) && !h.includes('済') && !h.includes('完了') && !h.includes('日時'));
          const statusCol = headers.findIndex((h) => h.includes('ステータス') || h.toLowerCase().includes('status'));
          const finishCol = headers.findIndex((h) => h.includes('完了日時') || h.includes('投稿完了日時'));
          const errCol = headers.findIndex((h) => h.includes('エラー'));

          for (let r = hdrIdx + 1; r < rawRows.length; r++) {
            const row = rawRows[r];
            if (!row) continue;
            const text = textCol !== -1 && row[textCol] ? String(row[textCol]).trim() : '';
            if (!text) continue;

            const statusRaw = statusCol !== -1 && row[statusCol] ? String(row[statusCol]).trim() : '未投稿';
            let status: PostItem['status'] = '未投稿';
            if (statusRaw.includes('削除') && statusRaw.includes('完了')) status = '投稿完了(削除済)';
            else if (statusRaw.includes('完了')) status = '投稿完了';
            else if (statusRaw.includes('中')) status = '投稿中';
            else if (statusRaw.includes('エラー')) status = 'エラー';

            const rowTheme = themeCol !== -1 && row[themeCol] ? String(row[themeCol]).trim() : '';
            const resolvedTheme = rowTheme || (isLegacyFlatPostSheetName(sName) ? '基本' : sName);

            allParsedPosts.push({
              id: idCol !== -1 && row[idCol] ? Number(row[idCol]) || (r - hdrIdx) : (r - hdrIdx),
              text,
              theme: resolvedTheme,
              themeTimeSlot: sheetTimeSlot || undefined,
              themeWeekdays: sheetWeekdays || undefined,
              timeSlot: slotCol !== -1 && row[slotCol] ? String(row[slotCol]).trim() : undefined,
              weekdays: wdCol !== -1 && row[wdCol] ? String(row[wdCol]).trim() : undefined,
              deleteAfter: delCol !== -1 && row[delCol] ? String(row[delCol]).trim() : undefined,
              intervalStr: sheetIntervalStr || undefined,
              mode: sheetMode,
              topic: topicCol !== -1 && row[topicCol] ? String(row[topicCol]).trim() : '',
              imagePath: imgCol !== -1 && row[imgCol] ? String(row[imgCol]).trim() : '',
              status,
              completedAt: finishCol !== -1 && row[finishCol] ? String(row[finishCol]).trim() : undefined,
              errorMessage: errCol !== -1 && row[errCol] ? String(row[errCol]).trim() : undefined,
            });
          }
        }
        if (allParsedPosts.length > 0) {
          result.posts = allParsedPosts;
        }

        // Check for 日常ポスト
        const dailySheetName = wb.SheetNames.find((name) => {
          const ws = wb.Sheets[name];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
          return isDailyGreetingSheet(name, rawRows);
        });
        if (dailySheetName) {
          const ws = wb.Sheets[dailySheetName];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
          if (rawRows.length > 1) {
            const slots: DailyGreetingSlot[] = [];
            for (let r = 1; r < rawRows.length; r++) {
              const row = rawRows[r];
              if (!row || !row[2]) continue;
              slots.push({
                id: `imported_daily_${r}`,
                slotName: String(row[0] || '枠名').trim(),
                timeRange: String(row[1] || '0:00-0:00').trim(),
                text: String(row[2]).trim(),
                enabled: String(row[3] || '有効').includes('有効'),
                lastPostedDate: row[4] ? String(row[4]).trim() : undefined,
                lastPostedTime: row[5] ? String(row[5]).trim() : undefined,
              });
            }
            if (slots.length > 0) {
              result.dailySlots = slots;
            }
          }
        }

        // Check for AIポスト sheet (完全分離)
        const aiSheetName = wb.SheetNames.find((name) => isAiPostSheetName(name));
        if (aiSheetName) {
          const ws = wb.Sheets[aiSheetName];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
          if (rawRows.length >= 2) {
            const cfg = createDefaultAiPostConfig();
            const isAiEnabledVal = (raw: any): boolean => {
              if (typeof raw === 'boolean') return raw;
              if (typeof raw === 'number') return raw >= 1;
              const s = String(raw ?? '').normalize('NFKC').trim().toLowerCase().replace(/[\s　]+/g, '');
              if (!s) return false;
              if (['無効', '停止', 'off', 'オフ', '0', 'false', 'no', '×', '✕', 'なし', '無し', 'しない', '-', 'ー'].includes(s)) return false;
              if (/^0(?:\.0+)?(?:\D|$)/.test(s)) return false;
              return true;
            };
            const applyHeaderPair = (hdrRow: any[], valRow: any[]) => {
              hdrRow.slice(0, 12).forEach((rawLbl, idx) => {
                const lbl = String(rawLbl ?? '').normalize('NFKC').trim();
                const v = valRow[idx] !== undefined && valRow[idx] !== null ? String(valRow[idx]).trim() : '';
                if (!lbl) return;
                if ((lbl.includes('実行時間') || lbl.includes('時間帯')) && v) cfg.activeHours = v;
                else if (lbl.includes('曜日') && v) cfg.weekdays = v;
                else if (lbl.includes('間隔') && v) cfg.intervalStr = v;
                else if (lbl.includes('有効') || lbl.includes('状態')) cfg.enabled = isAiEnabledVal(valRow[idx]);
                else if (lbl.includes('メモ') || lbl.includes('備考')) cfg.memo = v;
                else if ((lbl.includes('AIエンジン') || lbl === 'エンジン' || lbl.toUpperCase() === 'AI') && v) {
                  cfg.engine = normalizeAiEngineList(v);
                } else if (lbl.includes('モデル')) cfg.modelName = v;
                else if (lbl.includes('フォールバック')) cfg.fallbackCandidates = v;
                else if (lbl.includes('ウィンドウ') || lbl.toLowerCase().includes('window')) {
                  const sSync = v.normalize('NFKC').trim().toLowerCase();
                  cfg.aiWindowSync = !['0', 'off', 'オフ', 'false', '無効', 'なし', 'しない'].includes(sSync);
                } else if (lbl.includes('APIキー') || lbl.includes('接続URL') || lbl.toUpperCase().includes('API') || lbl.toUpperCase().includes('URL') || lbl.includes('キー')) cfg.apiKeyOrUrl = v;
                else if (lbl.includes('コミュニティ') || lbl.includes('トピック')) cfg.topic = v;
              });
            };

            let tblHdrIdx = -1;
            for (let r = 2; r < Math.min(55, rawRows.length); r++) {
              const rowArr = (rawRows[r] || []).map((c) => String(c ?? '').trim());
              const rowStr = rowArr.join(' ');
              if (rowStr.includes('生成されたポスト') || rowStr.includes('AI指示プロンプト・テーマ')) {
                tblHdrIdx = r;
                break;
              }
            }

            let secHdrIdx = -1;
            const topLimit = Math.min(rawRows.length - 1, tblHdrIdx !== -1 ? tblHdrIdx : 14, 14);
            for (let r = 0; r < topLimit; r++) {
              const rStr = (rawRows[r] || []).slice(0, 12).map((c) => String(c ?? '').normalize('NFKC').trim()).join(' ');
              if (rStr.includes('プロンプト項目') || rStr.includes('生成されたポスト') || rStr.includes('AI指示プロンプト・テーマ')) {
                if (rStr.includes('プロンプト項目')) secHdrIdx = r;
                break;
              }
              if (['実行時間', '時間帯', '有効', '状態', 'AIエンジン', 'AIモデル', 'ウィンドウ'].some((k) => rStr.includes(k))) {
                applyHeaderPair(rawRows[r] || [], rawRows[r + 1] || []);
              }
            }
            if (secHdrIdx === -1) {
              for (let r = 0; r < Math.min(45, rawRows.length); r++) {
                const rStr = (rawRows[r] || []).map((c) => String(c ?? '').normalize('NFKC').trim()).join(' ');
                if (rStr.includes('プロンプト項目')) {
                  secHdrIdx = r;
                  break;
                }
              }
            }

            let lblCol = 0;
            let valCol = 1;
            if (secHdrIdx !== -1) {
              (rawRows[secHdrIdx] || []).forEach((c, ci) => {
                const hs = String(c ?? '').normalize('NFKC').trim();
                if (hs.includes('プロンプト項目')) lblCol = ci;
                else if (hs.includes('設定内容') || hs.includes('AIへ送る') || hs.includes('内容')) valCol = ci;
              });
              if (valCol === lblCol) valCol = lblCol + 1;
            }

            // 14項目構造化プロンプト (00 導入文 〜 13 出力ルール) + コミュニティまたはトピック
            const sections: AiPromptSections = {
              intro: '', role: '', character: '', target: '', purpose: '', knowledgeDb: '', theme: '',
              cta: '', toneRule: '', postConditions: '', creationInstruction: '', selectionPolicy: '', ngRules: '', outputRule: '',
            };
            const labelToKey: Record<string, keyof AiPromptSections> = {
              '導入文': 'intro',
              '導入文（固定プロンプト）': 'intro',
              '固定プロンプト（冒頭指示）': 'intro',
              '固定プロンプト(冒頭指示)': 'intro',
              '固定プロンプト（冒頭）': 'intro',
              '固定プロンプト': 'intro',
              '冒頭指示': 'intro',
              'あなたの役割': 'role',
              '役割': 'role',
              'キャラ設定': 'character',
              'ターゲット層': 'target',
              'ポストの目的': 'purpose',
              '投稿の目的': 'purpose',
              'アカウント知識DB': 'knowledgeDb',
              'アカウント知識ＤＢ': 'knowledgeDb',
              '自店の強み・アピールポイント（USP）': 'knowledgeDb',
              '自店の強み・アピールポイント(USP)': 'knowledgeDb',
              '投稿テーマ（切り口）': 'theme',
              '投稿テーマ(切り口)': 'theme',
              '投稿テーマ': 'theme',
              '具体的なCTA（行動喚起）': 'cta',
              '具体的なCTA(行動喚起)': 'cta',
              '口調・文体ルール': 'toneRule',
              '口調・文体': 'toneRule',
              '文体ルール': 'toneRule',
              '今回のポスト条件・依頼内容': 'postConditions',
              '今回のポスト条件': 'postConditions',
              '依頼内容': 'postConditions',
              'ポスト作成指示': 'creationInstruction',
              'プロンプト': 'creationInstruction',
              '作成方針（自動選定）': 'selectionPolicy',
              '作成方針(自動選定)': 'selectionPolicy',
              '作成方針': 'selectionPolicy',
              'NGルール': 'ngRules',
              '出力ルール': 'outputRule',
              '出力形式': 'outputRule',
            };
            const normLabelToKey: Record<string, keyof AiPromptSections> = {};
            Object.entries(labelToKey).forEach(([k, v]) => {
              normLabelToKey[k.normalize('NFKC').trim()] = v;
            });
            const lookupSectionKey = (raw: string): keyof AiPromptSections | undefined => {
              const norm = raw.normalize('NFKC').trim();
              const stripped = norm.replace(/^\d{1,2}[\s　.．:：\-]+/, '').trim();
              return normLabelToKey[norm] || normLabelToKey[stripped];
            };
            const topicScanEnd = tblHdrIdx !== -1 ? tblHdrIdx : Math.min(45, rawRows.length);
            for (let r = 0; r < topicScanEnd; r++) {
              const rowTp = rawRows[r] || [];
              const rowStrsTp = rowTp.slice(0, 6).map((c) => String(c ?? '').normalize('NFKC').trim());
              const rowJoinTp = rowStrsTp.join(' ');
              if (rowJoinTp.includes('生成されたポスト') || rowJoinTp.includes('AI指示プロンプト・テーマ') || rowJoinTp.includes('プロンプト項目')) {
                continue;
              }
              for (let c = 0; c < rowStrsTp.length; c++) {
                const cLbl = rowStrsTp[c];
                if (!cLbl || cLbl.length > 24) continue;
                if ((cLbl.includes('コミュニティ') || cLbl.includes('トピック')) && !['案内', 'ガイド', '例', '※'].some((ex) => cLbl.includes(ex))) {
                  const vRight = c + 1 < rowTp.length && rowTp[c + 1] !== undefined && rowTp[c + 1] !== null ? String(rowTp[c + 1]).trim() : '';
                  let vTxtTp = vRight;
                  if (!vTxtTp && r + 1 < topicScanEnd) {
                    const rowBelow = rawRows[r + 1] || [];
                    const vb = c < rowBelow.length && rowBelow[c] !== undefined && rowBelow[c] !== null ? String(rowBelow[c]).trim() : '';
                    if (vb && !vb.includes('プロンプト項目') && !vb.startsWith('(') && !vb.startsWith('（') && !vb.startsWith('※') && !vb.startsWith('Threads投稿時')) {
                      vTxtTp = vb;
                    }
                  }
                  if (vTxtTp && !vTxtTp.startsWith('Threads投稿時') && !vTxtTp.startsWith('※')) {
                    cfg.topic = vTxtTp;
                  }
                  break;
                }
              }
            }
            const secScanStart = secHdrIdx !== -1 ? secHdrIdx + 1 : 4;
            const secScanEnd = tblHdrIdx !== -1 ? tblHdrIdx : Math.min(45, rawRows.length);
            let foundSectionRows = false;
            for (let r = Math.min(secScanStart, rawRows.length); r < Math.min(secScanEnd, rawRows.length); r++) {
              const row = rawRows[r] || [];
              const rowJoined = row.map((c) => String(c ?? '').trim()).join(' ');
              if (rowJoined.includes('生成されたポスト') || rowJoined.includes('AI指示プロンプト・テーマ') || rowJoined.includes('プロンプト項目')) {
                continue;
              }
              if (rowJoined.includes('ログイン不要(') || rowJoined.includes('カンマ(,)') || rowJoined.includes('実行時間') || rowJoined.includes('AIエンジン')) {
                continue;
              }
              const rawLbl = String((lblCol < row.length ? row[lblCol] : row[0]) ?? '').trim();
              if (!rawLbl) continue;
              const rawValCell = row[valCol] !== undefined && row[valCol] !== null ? row[valCol] : row[valCol + 1];
              const valB = rawValCell !== undefined && rawValCell !== null ? String(rawValCell).trim() : '';
              if ((rawLbl.includes('コミュニティ') || rawLbl.includes('トピック')) && !rawLbl.includes('案内') && !rawLbl.includes('ガイド')) {
                if (valB && !valB.startsWith('Threads投稿時') && !valB.startsWith('※')) {
                  cfg.topic = valB;
                }
                continue;
              }
              const secKey = lookupSectionKey(rawLbl);
              if (secKey) {
                foundSectionRows = true;
                sections[secKey] = valB;
              }
            }
            if (foundSectionRows) {
              cfg.promptSections = sections;
              if (sections.creationInstruction) cfg.promptTemplate = sections.creationInstruction;
            }

            const aiHistory: AiPostHistoryItem[] = [];
            if (tblHdrIdx !== -1) {
              const th = (rawRows[tblHdrIdx] || []).map((c) => String(c ?? '').trim());
              const idC = th.findIndex((h) => h.toUpperCase() === 'ID');
              const pC = th.findIndex((h) => h.includes('プロンプト') || h.includes('指示'));
              const topC = th.findIndex((h) => h.includes('トピック'));
              const delC = th.findIndex((h) => h.includes('削除時間'));
              const genC = th.findIndex((h) => h.includes('生成された'));
              const engC = th.findIndex((h) => h.includes('使用AI') || h.includes('エンジン'));
              const stC = th.findIndex((h) => h.includes('ステータス') || h.includes('状態'));
              const dtC = th.findIndex((h) => h.includes('完了日時'));
              const errC = th.findIndex((h) => h.includes('エラー'));

              for (let r = tblHdrIdx + 1; r < rawRows.length; r++) {
                const row = rawRows[r];
                if (!row) continue;
                const rawLbl0 = String(row[0] ?? '').trim();
                if (lookupSectionKey(rawLbl0)) continue;
                if (rawLbl0.includes('コミュニティ') || rawLbl0.includes('トピック')) continue;
                const rowStrChk = row.map((c) => String(c ?? '').trim()).join(' ');
                if (rowStrChk.includes('生成されたポスト') || rowStrChk.includes('AI指示プロンプト・テーマ') || rawLbl0.toUpperCase() === 'ID') continue;
                const promptVal = pC !== -1 && row[pC] ? String(row[pC]).trim() : '';
                const genVal = genC !== -1 && row[genC] ? String(row[genC]).trim() : '';
                if (!promptVal && !genVal) continue;
                const stRaw = stC !== -1 && row[stC] ? String(row[stC]).trim() : '指示待機';
                let st: AiPostHistoryItem['status'] = '指示待機';
                if (stRaw.includes('削除') && stRaw.includes('完了')) st = '投稿完了(削除済)';
                else if (stRaw.includes('完了')) st = '投稿完了';
                else if (stRaw.includes('エラー')) st = 'エラー';
                const topVal = topC !== -1 && row[topC] ? String(row[topC]).trim() : '';
                const delVal = delC !== -1 && row[delC] ? String(row[delC]).trim() : '';
                if (!cfg.promptTemplate && promptVal) cfg.promptTemplate = promptVal;
                if (!cfg.topic && topVal) cfg.topic = topVal;
                if (!cfg.deleteAfter && delVal) cfg.deleteAfter = delVal;
                aiHistory.push({
                  id: idC !== -1 && row[idC] ? Number(row[idC]) || (r - tblHdrIdx) : (r - tblHdrIdx),
                  prompt: promptVal || genVal,
                  generatedText: genVal || undefined,
                  topic: topVal || undefined,
                  deleteAfter: delVal || undefined,
                  engineUsed: engC !== -1 && row[engC] ? String(row[engC]).trim() : undefined,
                  status: st,
                  postedAt: dtC !== -1 && row[dtC] ? String(row[dtC]).trim() : undefined,
                  errorMessage: errC !== -1 && row[errC] ? String(row[errC]).trim() : undefined,
                });
              }
            }
            result.aiPostConfig = cfg;
            result.aiPostHistory = aiHistory;
            result.settings = { ...(result.settings || {}), aiPostConfig: cfg, aiPostHistory: aiHistory };
          }
        }

        // Check for 自動削除設定 sheet (or sheet containing 自動削除アクション)
        let delSheetName = wb.SheetNames.find((name) => isAutoDeleteSheetName(name));
        if (!delSheetName) {
          delSheetName = wb.SheetNames.find((name) => {
            const wsC = wb.Sheets[name];
            const rowsC = XLSX.utils.sheet_to_json<any[]>(wsC, { header: 1 });
            return rowsC.slice(0, 15).some((r) => (r || []).some((c) => String(c ?? '').includes('自動削除アクション')));
          });
        }
        if (delSheetName) {
          const wsDel = wb.Sheets[delSheetName];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(wsDel, { header: 1 });
          if (rawRows.length >= 2) {
            let hdrIdx = 0;
            const colMap = { action: 0, desc: 1, enabled: 2, min: 3, max: 4, maxCnt: 5, unit: 6 };
            for (let r = 0; r < Math.min(15, rawRows.length); r++) {
              const strs = (rawRows[r] || []).map((c) => String(c ?? '').normalize('NFKC').trim());
              const hasAct = strs.some((s) => s.includes('自動削除アクション') || ['アクション', '種別', '対象ポスト'].includes(s));
              const hasCombo = strs.some((s) => s.includes('自動削除')) && strs.some((s) => s.includes('最小') || s.includes('最大') || s.includes('単位'));
              if (hasAct || hasCombo) {
                hdrIdx = r;
                strs.forEach((s, ci) => {
                  const sl = s.toLowerCase();
                  if (s.includes('自動削除アクション') || ['アクション', '種別', '対象ポスト'].includes(s)) colMap.action = ci;
                  else if (s.includes('説明')) colMap.desc = ci;
                  else if (s.includes('自動削除') || sl.includes('on') || s.includes('有効') || s.includes('可否') || s.includes('状態')) colMap.enabled = ci;
                  else if (s.includes('最小')) colMap.min = ci;
                  else if (s.includes('最大時間') || (s.includes('最大') && !s.includes('件') && !s.includes('削除数'))) colMap.max = ci;
                  else if (s.includes('件数') || s.includes('最大削除')) colMap.maxCnt = ci;
                  else if (s.includes('単位')) colMap.unit = ci;
                });
                break;
              }
            }
            const parseAutoDelBoolTs = (raw: any): boolean => {
              if (typeof raw === 'boolean') return raw;
              if (typeof raw === 'number') return raw >= 1;
              const compact = String(raw ?? '').normalize('NFKC').trim().toLowerCase().replace(/[\s　]+/g, '');
              if (!compact) return false;
              if (['0', 'off', 'オフ', 'false', 'no', '無効', '停止', 'しない', 'なし', '無し', '残す', '×', '✕', '-', 'ー'].includes(compact)) return false;
              if (/^0(?:\.0+)?(?:\D|$)/.test(compact)) return false;
              if (['1', 'on', 'オン', 'true', 'yes', '有効', 'はい', '実行', 'enable', 'enabled', '○', '◯', '◎', '✓', '✔', 'あり', '有り', 'する'].includes(compact)) return true;
              if (/^1(?:\.0+)?(?:\D|$)/.test(compact) || ['on(', 'on=', 'on:', 'オン(', '有効('].some((p) => compact.startsWith(p))) return true;
              const num = Number(compact);
              return !Number.isNaN(num) && num >= 1;
            };
            const parsedDel = createDefaultAutoDeleteConfig();
            for (let r = hdrIdx + 1; r < rawRows.length; r++) {
              const row = rawRows[r] || [];
              let act = String(row[colMap.action] ?? '').normalize('NFKC').trim();
              if (!act) {
                const cand = row.slice(0, 7).map((c) => String(c ?? '').normalize('NFKC').trim()).find((s) => ['固定', 'fixed', '通常', 'テーマ', 'ai'].some((k) => s.toLowerCase().includes(k)));
                if (cand) act = cand;
              }
              if (!act) continue;
              const actL = act.toLowerCase();
              const isEn = parseAutoDelBoolTs(row[colMap.enabled]);
              const ruleParsed = normalizeAutoDeleteRule({
                enabled: isEn,
                minTime: Number(row[colMap.min] ?? 30),
                maxTime: Number(row[colMap.max] ?? 60),
                maxCountPerRun: Number(row[colMap.maxCnt] ?? 0),
                unit: normalizeAutoDeleteUnit(String(row[colMap.unit] ?? '分')),
              });
              if (act.includes('固定') || actL.includes('fixed') || act.includes('通常') || act.includes('テーマ')) {
                parsedDel.fixed = ruleParsed;
              } else if (actL.includes('ai')) {
                parsedDel.ai = ruleParsed;
              }
            }
            result.autoDeleteConfig = parsedDel;
            result.settings = { ...(result.settings || {}), autoDeleteConfig: parsedDel };
          }
        }

        // Check for AI出力NG語句 sheet (excluding Muse専用シート)
        let ngSheetName = wb.SheetNames.find((name) => isAiNgWordsSheetName(name));
        if (!ngSheetName) {
          ngSheetName = wb.SheetNames.find((name) => {
            if (isMuseSettingsSheetName(name)) return false;
            const wsC = wb.Sheets[name];
            const rowsC = XLSX.utils.sheet_to_json<any[]>(wsC, { header: 1 });
            return rowsC.slice(0, 5).some((r) => (r || []).some((c) => String(c ?? '').includes('NG語句')));
          });
        }
        if (ngSheetName) {
          const wsNg = wb.Sheets[ngSheetName];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(wsNg, { header: 1 });
          if (rawRows.length >= 2) {
            let hdrIdx = 0;
            for (let r = 0; r < Math.min(5, rawRows.length); r++) {
              const sRow = (rawRows[r] || []).map((c) => String(c ?? '').trim());
              if (sRow.some((s) => s.includes('NG語句') || s.includes('有効'))) {
                hdrIdx = r;
                break;
              }
            }
            const parsedNg: AiNgWordItem[] = [];
            for (let r = hdrIdx + 1; r < rawRows.length; r++) {
              const row = rawRows[r] || [];
              const phrase = String(row[0] ?? '').trim();
              if (!phrase) continue;
              const enVal = row.length > 1 ? row[1] : '1=ON';
              const memoVal = row.length > 2 ? String(row[2] ?? '').trim() : '';
              parsedNg.push({
                phrase,
                enabled: parseOnOffBoolean(enVal, true),
                memo: memoVal,
              });
            }
            if (parsedNg.length > 0) {
              result.aiNgWords = normalizeAiNgWords(parsedNg);
              result.settings = { ...(result.settings || {}), aiNgWords: result.aiNgWords };
            }
          }
        }

        // Check for 検知・ログアウト対策設定 sheet
        let detSheetName = wb.SheetNames.find((name) => isDetectionSettingsSheetName(name));
        if (!detSheetName) {
          detSheetName = wb.SheetNames.find((name) => {
            const wsC = wb.Sheets[name];
            const rowsC = XLSX.utils.sheet_to_json<any[]>(wsC, { header: 1 });
            return rowsC.slice(0, 12).some((r) => (r || []).some((c) => String(c ?? '').includes('検知対策項目')));
          });
        }
        if (detSheetName) {
          const wsDet = wb.Sheets[detSheetName];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(wsDet, { header: 1 });
          const parsedDet: Partial<DetectionSettingsConfig> = {};
          let foundDet = false;
          for (const row of rawRows) {
            if (!row || row.length < 2) continue;
            const k = String(row[0] ?? '').normalize('NFKC').trim();
            const v = row[1];
            if (!k) continue;
            if (k.includes('画面表示')) { parsedDet.showBrowser = parseOnOffBoolean(v, true); foundDet = true; }
            else if (k.includes('同時稼働ガード')) { parsedDet.concurrentGuard = parseOnOffBoolean(v, true); foundDet = true; }
            else if (k.includes('ステルス') || k.includes('環境整合')) { parsedDet.stealthConsistency = parseOnOffBoolean(v, true); foundDet = true; }
            else if (k.includes('起動時ウォームアップ')) { parsedDet.startupWarmup = parseOnOffBoolean(v, true); foundDet = true; }
            else if (k.includes('待機中ウォームアップ')) { parsedDet.idleWarmup = parseOnOffBoolean(v, true); foundDet = true; }
          }
          if (foundDet) {
            result.detectionSettings = normalizeDetectionSettings(parsedDet);
            result.settings = { ...(result.settings || {}), detectionSettings: result.detectionSettings };
          }
        }

        // Check for スキップ・再試行設定 sheet (or combined fallback scan across non-post sheets)
        const retryCandidateNames: string[] = [];
        const rsExact = wb.SheetNames.find((name) => isRetrySkipSettingsSheetName(name));
        if (rsExact) retryCandidateNames.push(rsExact);
        if (detSheetName && !retryCandidateNames.includes(detSheetName)) retryCandidateNames.push(detSheetName);
        for (const sName of wb.SheetNames) {
          if (!retryCandidateNames.includes(sName) && isSystemSheetName(sName) && !isMuseSettingsSheetName(sName) && !isApiAiSheetName(sName)) {
            retryCandidateNames.push(sName);
          }
        }
        for (const sName of retryCandidateNames) {
          const wsRs = wb.Sheets[sName];
          const rawRows = XLSX.utils.sheet_to_json<any[]>(wsRs, { header: 1 });
          const parsedRs: Partial<RetrySkipSettingsConfig> = {};
          let foundRs = false;
          const parseNum = (raw: any, defVal: number, isInt: boolean): number => {
            if (typeof raw === 'number' && !Number.isNaN(raw)) return isInt ? Math.floor(raw) : raw;
            const m = String(raw ?? '').normalize('NFKC').match(/\d+(?:\.\d+)?/);
            if (!m) return defVal;
            const num = Number(m[0]);
            return Number.isNaN(num) ? defVal : isInt ? Math.floor(num) : num;
          };
          for (const row of rawRows) {
            if (!row || row.length < 2) continue;
            const k = String(row[0] ?? '').normalize('NFKC').trim();
            const v = row[1];
            if (!k) continue;
            if (k.includes('同一AI再試行回数')) {
              parsedRs.sameAiRetryCount = Math.max(1, parseNum(v, 3, true));
              foundRs = true;
            } else if (k.includes('同一AI再試行')) {
              parsedRs.sameAiRetry = parseOnOffBoolean(v, true);
              foundRs = true;
            } else if (k.includes('スキップ時待機時間最小') || (k.includes('待機時間') && k.includes('最小'))) {
              parsedRs.skipWaitMinMinutes = Math.max(0, parseNum(v, 0, false));
              foundRs = true;
            } else if (k.includes('スキップ時待機時間最大') || (k.includes('待機時間') && k.includes('最大'))) {
              parsedRs.skipWaitMaxMinutes = Math.max(0, parseNum(v, 0, false));
              foundRs = true;
            } else if (k.includes('スキップ時DB登録') || k.includes('DB登録')) {
              parsedRs.registerSkipDb = parseOnOffBoolean(v, false);
              foundRs = true;
            } else if (k.includes('AI出力NG語句チェック') || k.includes('NG語句チェック')) {
              parsedRs.aiNgCheck = parseOnOffBoolean(v, true);
              foundRs = true;
            }
          }
          if (foundRs) {
            result.retrySkipSettings = normalizeRetrySkipSettings(parsedRs);
            result.settings = { ...(result.settings || {}), retrySkipSettings: result.retrySkipSettings };
            break;
          }
        }

        resolve(result);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsArrayBuffer(file);
  });
}
