/**
 * Spintax and dynamic content processing utilities
 */

export function parseSpintax(text: string): string {
  if (!text) return '';
  let result = text;
  const spintaxRegex = /\{([^{}]+)\}/g;
  
  // Recursively resolve nested or consecutive spintax blocks
  let safetyLimit = 10;
  while (spintaxRegex.test(result) && safetyLimit > 0) {
    result = result.replace(spintaxRegex, (_match, group) => {
      const choices = group.split('|');
      const pick = choices[Math.floor(Math.random() * choices.length)];
      return pick.trim();
    });
    safetyLimit--;
  }

  // Dynamic date/time placeholders
  const now = new Date();
  const year = now.getFullYear();
  const month = now.getMonth() + 1;
  const date = now.getDate();
  const weekdays = ['日曜日', '月曜日', '火曜日', '水曜日', '木曜日', '金曜日', '土曜日'];
  const weekday = weekdays[now.getDay()];

  result = result
    .replace(/\{today\}/gi, `${year}年${month}月${date}日(${weekday.charAt(0)})`)
    .replace(/\{date\}/gi, `${month}月${date}日`)
    .replace(/\{month\}/gi, `${month}月`)
    .replace(/\{day\}/gi, `${date}日`)
    .replace(/\{weekday\}/gi, weekday);

  return result;
}

/**
 * Extracts numeric user ID from auth_token / sessionid
 * Supports formats: "47094044745:HP477WPO..." or "59443198637%3AoWW..."
 */
export function extractUserIdFromToken(token: string): string {
  if (!token) return '';
  const decoded = decodeURIComponent(token.trim());
  if (decoded.includes(':')) {
    const parts = decoded.split(':');
    if (/^\d+$/.test(parts[0])) return parts[0];
  }
  if (token.includes('%3A') || token.includes('%3a')) {
    const parts = token.split(/%3[Aa]/);
    if (/^\d+$/.test(parts[0])) return parts[0];
  }
  return '';
}

/**
 * Resolves image path from cell or detects embedded image filename in post text
 */
export function resolveImagePath(
  rawImgPath?: string,
  postText?: string,
  customImages?: Record<string, string>
): string {
  if (rawImgPath && rawImgPath.trim()) {
    const clean = rawImgPath.trim();
    if (customImages) {
      const base = clean.split(/[\\/]/).pop() || clean;
      if (customImages[clean]) return customImages[clean];
      if (customImages[base]) return customImages[base];
    }
    if (clean.includes('image2.png')) return '/images/image2.png';
    if (clean.includes('image.png')) return '/images/image.png';
    if (clean.startsWith('http://') || clean.startsWith('https://') || clean.startsWith('data:')) {
      return clean;
    }
    return clean;
  }

  if (postText) {
    if (postText.includes('image2.png')) return '/images/image2.png';
    if (postText.includes('image.png')) return '/images/image.png';
  }

  return '';
}

export interface ParsedDeleteDelay {
  minSec: number;
  maxSec: number;
  label: string;
}

/**
 * Parses per-post 削除時間 spec strings like:
 * - "30～60", "30-60", "30分～60分" -> { minSec: 1800, maxSec: 3600, label: "30〜60分" }
 * - "1～3時間", "10～30秒", "45分", "2時間"
 * - Blank / "0" / "削除しない" / "残す" -> null
 */
export function parseDeleteDelaySpec(raw?: string): ParsedDeleteDelay | null {
  if (!raw) return null;
  const s = raw.normalize('NFKC').trim();
  if (!s || s.startsWith('(') || s.startsWith('（') || s.startsWith('※')) return null;

  const lowCompact = s.toLowerCase().replace(/[\s　]+/g, '');
  if (['nan', 'none', 'null', '0', 'なし', '無し', '削除しない', '残す', 'off', 'no', 'false', '-', 'ー'].includes(lowCompact)) {
    return null;
  }

  const detectUnit = (tok: string, defaultMult = 60): { mult: number; unit: string } => {
    const low = tok.toLowerCase();
    if (tok.includes('時間') || /\d\s*(?:hr|hrs|hour|hours|h)\b/i.test(low)) {
      return { mult: 3600, unit: '時間' };
    }
    if (tok.includes('秒') || /\d\s*(?:sec|secs|second|seconds|s)\b/i.test(low)) {
      return { mult: 1, unit: '秒' };
    }
    if (tok.includes('分') || /\d\s*(?:min|mins|minute|minutes|m)\b/i.test(low)) {
      return { mult: 60, unit: '分' };
    }
    return { mult: defaultMult, unit: defaultMult === 3600 ? '時間' : defaultMult === 1 ? '秒' : '分' };
  };

  const normalized = s.replace(/\s*(?:[〜～~ー−―‐–—\-]|から|\bto\b)\s*/gi, '-');
  if (normalized.includes('-')) {
    const [p1, p2] = normalized.split('-', 2);
    const m1 = p1.match(/\d+(?:\.\d+)?/);
    const m2 = p2.match(/\d+(?:\.\d+)?/);
    if (m1 && m2) {
      const u2 = detectUnit(p2, 60);
      const u1 = detectUnit(p1, u2.mult);
      const v1 = parseFloat(m1[0]) * u1.mult;
      const v2 = parseFloat(m2[0]) * u2.mult;
      const minSec = Math.max(1, Math.round(Math.min(v1, v2)));
      const maxSec = Math.max(minSec, Math.round(Math.max(v1, v2)));
      const label = u1.unit === u2.unit ? `${m1[0]}〜${m2[0]}${u2.unit}` : `${m1[0]}${u1.unit}〜${m2[0]}${u2.unit}`;
      return { minSec, maxSec, label };
    }
  }

  const mSingle = s.match(/\d+(?:\.\d+)?/);
  if (mSingle) {
    const u = detectUnit(s, 60);
    const val = parseFloat(mSingle[0]);
    if (val <= 0) return null;
    const sec = Math.max(1, Math.round(val * u.mult));
    return { minSec: sec, maxSec: sec, label: `${mSingle[0]}${u.unit}` };
  }

  return null;
}

export function formatDurationJp(seconds: number): string {
  const s = Math.max(0, Math.round(seconds));
  const h = Math.floor(s / 3600);
  const m = Math.floor((s % 3600) / 60);
  const rem = s % 60;
  if (h > 0) return m > 0 ? `${h}時間${m}分` : `${h}時間`;
  if (m > 0) return rem > 0 ? `${m}分${rem}秒` : `${m}分`;
  return `${rem}秒`;
}

import type { AccountAutoDeleteConfig, AiEngineId, AiPostConfig, AiPromptSections, AutoDeleteRuleConfig, AutoDeleteTimeUnit } from '../types';

export interface AiEngineMeta {
  id: AiEngineId;
  label: string;
  defaultModel: string;
  modeNote: string;
  placeholderKeyOrUrl: string;
}

export const AI_ENGINES_META: AiEngineMeta[] = [
  { id: 'pollinations', label: 'pollinations (Pollinations 無料HTTP)', defaultModel: 'openai', modeNote: '登録・APIキー不要 HTTP直結', placeholderKeyOrUrl: '空欄可 (HTTP直接生成)' },
  { id: 'plai', label: 'plai (PLAI.chat 無料Web)', defaultModel: 'free', modeNote: 'AI専用Window推奨 / 登録不要', placeholderKeyOrUrl: '空欄可 (AI専用Windowで自動実行)' },
  { id: 'groq', label: 'groq (Groq高速API)', defaultModel: 'llama-3.3-70b-versatile', modeNote: 'API / 自動フォールバック対応', placeholderKeyOrUrl: 'gsk_... (Groq APIキー)' },
  { id: 'gemini', label: 'gemini (Google Gemini)', defaultModel: 'gemini-2.5-flash', modeNote: 'ログイン不要Web / 無料枠API両対応', placeholderKeyOrUrl: '空欄可 (Gemini Web) / APIキー(AIza...)' },
  { id: 'duckai', label: 'duckai (Duck.ai 無料チャット)', defaultModel: 'gpt-4o-mini', modeNote: 'AI専用Window推奨 / 無料', placeholderKeyOrUrl: '空欄可 (AI専用Windowで自動実行)' },
  { id: 'venice', label: 'venice (Venice AI)', defaultModel: 'llama-3.3-70b', modeNote: 'API または AI専用Window', placeholderKeyOrUrl: 'Venice APIキー (空欄でWindow利用可)' },
  { id: 'deepai', label: 'deepai (DeepAI)', defaultModel: 'standard', modeNote: 'API または AI専用Window', placeholderKeyOrUrl: 'DeepAI APIキー (空欄でWindow利用可)' },
  { id: 'chatgpt', label: 'chatgpt (OpenAI ChatGPT)', defaultModel: 'gpt-4o-mini', modeNote: 'API または AI専用Window', placeholderKeyOrUrl: 'sk-... (空欄でAI専用Window利用可)' },
  { id: 'qwen', label: 'qwen (Qwen Chat / DashScope)', defaultModel: 'qwen-plus', modeNote: 'API または AI専用Window', placeholderKeyOrUrl: 'DashScope APIキー (空欄でWindow利用可)' },
  { id: 'mistral', label: 'mistral (Mistral / Le Chat)', defaultModel: 'mistral-small-latest', modeNote: 'API または AI専用Window', placeholderKeyOrUrl: 'Mistral APIキー (空欄でWindow利用可)' },
  { id: 'grok', label: 'grok (xAI Grok)', defaultModel: 'grok-3-mini', modeNote: 'API または AI専用Window', placeholderKeyOrUrl: 'xai-... (空欄でAI専用Window利用可)' },
  { id: 'deepseek', label: 'deepseek (DeepSeek)', defaultModel: 'deepseek-chat', modeNote: 'API または AI専用Window', placeholderKeyOrUrl: 'sk-... (空欄でAI専用Window利用可)' },
  { id: 'claude', label: 'claude (Anthropic Claude)', defaultModel: 'claude-3-5-haiku-latest', modeNote: 'API または AI専用Window', placeholderKeyOrUrl: 'sk-ant-... (空欄でAI専用Window利用可)' },
  { id: 'perplexity', label: 'perplexity (Perplexity Sonar)', defaultModel: 'sonar', modeNote: 'API または AI専用Window', placeholderKeyOrUrl: 'pplx-... (空欄でAI専用Window利用可)' },
  { id: 'copilot', label: 'copilot (Microsoft Copilot)', defaultModel: 'copilot-web', modeNote: 'AI専用Window / 互換URL', placeholderKeyOrUrl: '空欄可 (AI専用Window または 接続URL)' },
  { id: 'openrouter', label: 'openrouter (OpenRouter)', defaultModel: 'google/gemini-2.0-flash-exp:free', modeNote: 'API専用 (統合ゲートウェイ)', placeholderKeyOrUrl: 'sk-or-v1-... (OpenRouter APIキー)' },
  { id: 'ollama', label: 'ollama (ローカルOllama)', defaultModel: 'llama3.2', modeNote: 'ローカル接続URL (完全無料)', placeholderKeyOrUrl: 'http://127.0.0.1:11434 (空欄=既定URL)' },
  { id: 'lmstudio', label: 'lmstudio (LM Studioローカル)', defaultModel: 'local-model', modeNote: 'ローカルOpenAI互換URL', placeholderKeyOrUrl: 'http://127.0.0.1:1234 (空欄=既定URL)' },
  { id: 'chrome_builtin', label: 'chrome_builtin (Chrome内蔵AI)', defaultModel: 'gemini-nano', modeNote: '固定AI専用Window内蔵AI専用', placeholderKeyOrUrl: '空欄可 (固定AI専用Window内で実行)' },
];

export interface AiPromptSectionDef {
  num: string;
  key: keyof AiPromptSections;
  label: string;
  defaultValue: string;
  description: string;
  wrapHeader?: boolean;
}

export const AI_PROMPT_SECTION_META: AiPromptSectionDef[] = [
  {
    num: '00',
    key: 'intro',
    label: '導入文',
    wrapHeader: false,
    defaultValue: '以下の内容を確認したうえで、設定されたキャラ・指示に沿った魅力的なスレッズのポストのメッセージを作成してください。',
    description: 'AIへ渡す全体の導入文（固定プロンプト）です（【】なしで先頭にそのまま送信／内容変更や空欄での省略が可能）',
  },
  {
    num: '01',
    key: 'role',
    label: 'あなたの役割',
    wrapHeader: true,
    defaultValue: 'あなたは読者の悩みや関心に寄り添いながら、分かりやすく魅力的な日本語のThreads(スレッズ)投稿を作成するプロのSNS運用担当です。',
    description: 'AIにどのような立場で投稿を作成させるかを設定します（空欄で省略可）',
  },
  {
    num: '02',
    key: 'character',
    label: 'キャラ設定',
    wrapHeader: true,
    defaultValue: 'あなたはThreads(スレッズ)で役立つ発信をする親しみやすく魅力的なユーザーです。',
    description: 'アカウントの人物像・性格・立場を設定します（空欄で省略可）',
  },
  {
    num: '03',
    key: 'target',
    label: 'ターゲット層',
    wrapHeader: true,
    defaultValue: '日々の暮らしや仕事を少し良くしたいと思っている20〜40代のユーザー。小さな悩みや気づきに共感しやすい層。',
    description: '誰に向けて発信するのか（読者の属性・悩み・興味関心）を設定します（空欄で省略可）',
  },
  {
    num: '04',
    key: 'purpose',
    label: 'ポストの目的',
    wrapHeader: true,
    defaultValue: '読者の疑問や不安を和らげ、安心感と信頼を積み重ねながら自然な共感・保存・プロフィール確認につなげること。',
    description: '発信によって何を達成したいのかを設定します（空欄で省略可）',
  },
  {
    num: '05',
    key: 'knowledgeDb',
    label: 'アカウント知識DB',
    wrapHeader: true,
    defaultValue: '・初めての方でも不安なく一歩を踏み出せる丁寧な事前サポート\n・自分のペースで無理なく続けやすい柔軟な環境と安心感\n・プライバシーへの配慮と相談しやすい雰囲気',
    description: '投稿作成に使用する専門知識・店舗情報・自店の強み（USP）などを記述します（空欄で省略可）',
  },
  {
    num: '06',
    key: 'theme',
    label: '投稿テーマ（切り口）',
    wrapHeader: true,
    defaultValue: '読者が日常でふと感じる小さな疑問や不安への共感と、安心感につながる視点の共有',
    description: 'どのような話題をどんな視点で発信するかを設定します（複数見出し・箇条書き・カンマ「,」区切り時は毎回1項目ずつ自動順番ループ／空欄で省略可）',
  },
  {
    num: '07',
    key: 'cta',
    label: '具体的なCTA（行動喚起）',
    wrapHeader: true,
    defaultValue: '押し売り感は出さず、興味を持った読者が自然に保存・リプライ・プロフィールの案内ページ確認をしたくなる一言で締めくくること。',
    description: '読者にどのような行動を促すかを設定します（空欄で省略可）',
  },
  {
    num: '08',
    key: 'toneRule',
    label: '口調・文体ルール',
    wrapHeader: true,
    defaultValue: '一人称は使わず自然なです・ます調で、親しみやすく柔らかい文体にしてください。絵文字は文末に0〜1個まで、感嘆符（！）の連続は控えてください。',
    description: '言葉遣い・文章の長さ・絵文字などのルールを設定します（空欄で省略可）',
  },
  {
    num: '09',
    key: 'postConditions',
    label: '今回のポスト条件・依頼内容',
    wrapHeader: true,
    defaultValue: 'ターゲット層の悩みや関心に寄り添い、アカウント知識DBや今回の投稿テーマ（切り口）を自然に織り交ぜた共感性の高い投稿にしてください。',
    description: '今回作成するポストのテーマや条件・盛り込みたい前提を記述します（空欄で省略可）',
  },
  {
    num: '10',
    key: 'creationInstruction',
    label: 'ポスト作成指示',
    wrapHeader: true,
    defaultValue: '上記の前提・役割・目的に沿って、読者が思わず共感や保存をしたくなる自然な日本語のThreadsポストを1つ作成してください。ハッシュタグや絵文字の多用は控えてください。',
    description: '投稿文を作成する際の具体的な手順を記述します（空欄で省略可）',
  },
  {
    num: '11',
    key: 'selectionPolicy',
    label: '作成方針（自動選定）',
    wrapHeader: true,
    defaultValue:
      '設定されたキャラ・指示に沿った切り口を内部で3パターン（共感・補足・視点の共有など）検討し、対象の投稿に最も自然で噛み合っている1つだけを選んでください。\n※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つのポストの本文のみを出力してください。',
    description: 'テーマ・構成・切り口などの自動選択方針を設定します（内容変更や空欄での省略が可能）',
  },
  {
    num: '12',
    key: 'ngRules',
    label: 'NGルール',
    wrapHeader: true,
    defaultValue:
      '・「素晴らしいですね！」「応援しています！」などの定型的なお世辞やAIっぽい表現は禁止\n・宣伝・営業・勧誘・誇張・虚偽情報・過度なハッシュタグ（#）は禁止',
    description: '禁止事項・誇張・虚偽情報などアカウント別のNGルールを記述します（空欄で省略可）',
  },
  {
    num: '13',
    key: 'outputRule',
    label: '出力ルール',
    wrapHeader: true,
    defaultValue:
      '※出力は投稿するメッセージ本文のみ（140〜400文字以内・1投稿分）で返してください。挨拶や前置き（例：「了解しました」「投稿案:」）や引用符などの余計な注釈、Web検索時のURL・リンク・出典・引用番号（[1]など）は一切含めないでください。',
    description: '文字数・投稿数・出力形式などの最終整形ルールです（空欄で省略可）',
  },
];

export function createDefaultAiPromptSections(
  overrides?: Partial<AiPromptSections>
): AiPromptSections {
  const ov = (overrides || {}) as Partial<AiPromptSections> & {
    fixedIntro?: string;
    usp?: string;
    prompt?: string;
  };
  const byKey = (k: keyof AiPromptSections) =>
    AI_PROMPT_SECTION_META.find((m) => m.key === k)?.defaultValue || '';
  return {
    intro: ov.intro ?? ov.fixedIntro ?? byKey('intro'),
    role: ov.role ?? byKey('role'),
    character: ov.character ?? byKey('character'),
    target: ov.target ?? byKey('target'),
    purpose: ov.purpose ?? byKey('purpose'),
    knowledgeDb: ov.knowledgeDb ?? ov.usp ?? byKey('knowledgeDb'),
    theme: ov.theme ?? byKey('theme'),
    cta: ov.cta ?? byKey('cta'),
    toneRule: ov.toneRule ?? byKey('toneRule'),
    postConditions: ov.postConditions ?? byKey('postConditions'),
    creationInstruction: ov.creationInstruction ?? ov.prompt ?? byKey('creationInstruction'),
    selectionPolicy: ov.selectionPolicy ?? byKey('selectionPolicy'),
    ngRules: ov.ngRules ?? byKey('ngRules'),
    outputRule: ov.outputRule ?? byKey('outputRule'),
  };
}

export const AI_LOGIN_FREE_ENGINES: AiEngineId[] = [
  'duckai',
  'gemini',
  'venice',
  'plai',
  'deepai',
  'copilot',
  'pollinations',
];

export const DEFAULT_AI_FAILOVER_ORDER: AiEngineId[] = [
  'duckai',
  'gemini',
  'venice',
  'plai',
  'deepai',
  'copilot',
  'pollinations',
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
];

const VALID_AI_ENGINE_SET = new Set<string>(AI_ENGINES_META.map((m) => m.id));

export function parseCommaTokens(raw?: string): string[] {
  if (!raw) return [];
  return String(raw)
    .split(/[,，、;；]+/)
    .map((t) => t.trim())
    .filter(Boolean);
}

export function parseTopicCandidates(rawVal?: string): string[] {
  if (!rawVal) return [];
  const tokens = String(rawVal).split(/[,，、/|\n]+/);
  const cleaned: string[] = [];
  for (const tok of tokens) {
    const clean = tok.trim().replace(/^#+/, '').trim();
    if (!clean) continue;
    const low = clean.toLowerCase();
    if (low === 'none' || low === 'nan') continue;
    if (/^\+?\d+(\.0+)?$/.test(clean)) continue;
    if (!cleaned.includes(clean)) cleaned.push(clean);
  }
  return cleaned;
}

export function parseAiEngineList(raw?: string): AiEngineId[] {
  if (!raw) return ['duckai'];
  const tokens = String(raw)
    .split(/[,，、;；/\s]+/)
    .map((t) => t.trim().toLowerCase())
    .filter(Boolean);
  const res: AiEngineId[] = [];
  for (const tok of tokens) {
    if (VALID_AI_ENGINE_SET.has(tok) && !res.includes(tok as AiEngineId)) {
      res.push(tok as AiEngineId);
    }
  }
  return res.length > 0 ? res : ['duckai'];
}

export function normalizeAiEngineList(raw?: string): string {
  return parseAiEngineList(raw).join(', ');
}

export function getAiFailoverChainPreview(
  engineRaw?: string,
  fallbackRaw?: string
): AiEngineId[] {
  const primaries = parseAiEngineList(engineRaw);
  const fbTrim = String(fallbackRaw || '').trim();
  if (['off', 'none', 'no', '0', 'false', 'なし', '無効', '切替なし'].includes(fbTrim.toLowerCase())) {
    return primaries;
  }
  const chain = [...primaries];
  if (fbTrim) {
    const fbTokens = fbTrim
      .split(/[,，、;；/\s]+/)
      .map((t) => t.trim().toLowerCase())
      .filter(Boolean);
    for (const tok of fbTokens) {
      if (VALID_AI_ENGINE_SET.has(tok) && !chain.includes(tok as AiEngineId)) {
        chain.push(tok as AiEngineId);
      }
    }
    return chain;
  }
  for (const cand of DEFAULT_AI_FAILOVER_ORDER) {
    if (!chain.includes(cand)) chain.push(cand);
  }
  return chain;
}

export function createDefaultAiPostConfig(overrides?: Partial<AiPostConfig>): AiPostConfig {
  return {
    enabled: false,
    activeHours: '0:00-0:00',
    weekdays: '毎日',
    intervalStr: '120〜360分',
    memo: '例: フレンドリーで共感されやすい口調・絵文字1〜2個・ハッシュタグは1個まで（カンマ区切りでエンジン・モデル・API複数指定＆失敗時自動切替に対応）',
    engine: 'duckai',
    modelName: '',
    fallbackCandidates: '',
    aiWindowSync: true,
    apiKeyOrUrl: '',
    promptTemplate: '',
    topic: '',
    deleteAfter: '',
    ...(overrides || {}),
    promptSections: createDefaultAiPromptSections(overrides?.promptSections),
  };
}

export interface AiThemeGroup {
  title: string;
  parentTitle?: string;
  headingKind?: string;
  description?: string;
  isExplicit?: boolean;
  key: string;
  items: string[];
}

function normalizeAiThemeKey(text: string): string {
  const nfkc = text.normalize('NFKC').trim().toLowerCase();
  const stripped = nfkc
    .replace(/^[\s■◆▼★☆◎□◇●○▶▷【】[\]()（）#・•◦‣▪▫\-*＊0-9.．:：、]+/, '')
    .replace(/[\s　:：\-—_]+/g, '');
  return stripped || nfkc;
}

function splitCommaThemeItems(rawLine: string): string[] {
  const txt = String(rawLine || '').trim();
  if (!txt || txt.includes('。')) return [];
  if (!txt.includes(',') && !txt.includes('，')) return [];
  const parts = txt
    .split(/(?<!\d)[,，]|[,，](?!\d{3}(?:\D|$))/)
    .map((p) => p.trim())
    .filter(Boolean);
  return parts.length >= 2 ? parts : [];
}

export function parseAiThemeHierarchy(rawTheme: string): AiThemeGroup[] {
  const text = String(rawTheme || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  if (!text) return [];

  const lines = text.split('\n');
  const reHr = /^\s*[-=*_─━―]{3,}\s*$/;
  const reBullet = /^\s*(?:[・•◦‣▪▫]|[-*＊]\s+|[①-⑳]\s*|[（(]\d{1,2}[)）]\s*)\s*(.+)$/;
  const reIndentedNum = /^\s{2,}\d{1,2}[.．)）:：]\s*(.+)$/;
  const reNumLine = /^\s*\d{1,2}[.．)）:：]\s*(.+)$/;
  const reExplicitHeading =
    /^\s*(?:[■◆▼★☆◎□◇●○▶▷]\s*\S|【[^】]{1,40}】|#{1,4}\s+\S|テーマ\s*[A-Za-zＡ-Ｚ0-9０-９一-十①-⑳]|[（([]?[A-Za-zＡ-Ｚ][)）\]．.：:]\s*\S*|[A-Za-zＡ-Ｚ]\s+[^\x00-\x7F])/;
  const reLetteredOrNumberedHead =
    /^\s*(?:[#■◆▼★☆◎□◇●○▶▷\s]*)(?:テーマ\s*[A-Za-zＡ-Ｚ0-9０-９一-十①-⑳]|[（([]?[A-Za-zＡ-Ｚ][)）\]．.：:]\s*\S|\d{1,2}[.．)）:：]\s*\S)/;
  const reOverviewBanner =
    /^\s*(?:\d{1,2}[.．)）:：]\s*|[#■◆▼★☆◎□◇●○▶▷\s]*)?(?:(?:投稿|発信)?(?:テーマ|カテゴリー|カテゴリ)(?:一覧|リスト)(?:\s*(?:【[^】]*】|\([^)]*\)|（[^）]*）))?|【\s*全\s*\d+\s*(?:カテゴリー|カテゴリ|テーマ)\s*】)\s*$/;
  const reMetaHeading =
    /(?:テーマ(?:選択|選定|一覧|方針)|(?:選択|選定|運用|投稿|作成)(?:の)?ルール|特に(?:重視|意識|強化)する(?:カテゴリー|カテゴリ|テーマ)|重点(?:カテゴリー|カテゴリ|テーマ)|注意事項|補足説明|カテゴリー一覧|カテゴリ一覧|発信テーマ一覧)/;

  const nonEmpty = lines.map((ln) => {
    const stripped = ln.trim();
    if (!stripped || reHr.test(stripped)) return { stripped: '', indent: 0, isBlank: true };
    const indent = ln.length - ln.replace(/^[ \t　]+/, '').length;
    return { stripped, indent, isBlank: false };
  });

  const hasExplicitHeadings = nonEmpty.some(
    (row) =>
      !row.isBlank &&
      !reOverviewBanner.test(row.stripped) &&
      reExplicitHeading.test(row.stripped) &&
      !reBullet.test(row.stripped)
  );

  let hasNumberedBulletSections = false;
  if (!hasExplicitHeadings) {
    const topNumCnt = nonEmpty.filter(
      (row) =>
        !row.isBlank &&
        row.indent === 0 &&
        reNumLine.test(row.stripped) &&
        !reOverviewBanner.test(row.stripped) &&
        !reBullet.test(row.stripped)
    ).length;
    const bulletCnt = nonEmpty.filter(
      (row) => !row.isBlank && (reBullet.test(row.stripped) || reIndentedNum.test(row.stripped))
    ).length;
    if (topNumCnt >= 2 && bulletCnt >= 2) {
      hasNumberedBulletSections = true;
    }
  }

  const getHeadingKind = (st: string, ind: number): string => {
    if (/^\s*#{1}\s+\S/.test(st)) return 'h1';
    if (/^\s*#{2,}\s+\S/.test(st)) return 'h2';
    if (
      /^\s*(?:テーマ\s*[A-Za-zＡ-Ｚ0-9０-９一-十①-⑳]|[（([]?[A-Za-zＡ-Ｚ][)）\]．.：:]\s*\S*|[A-Za-zＡ-Ｚ]\s+[^\x00-\x7F])/.test(
        st
      )
    ) {
      return 'lettered';
    }
    if (/^\s*【[^】]{1,40}】/.test(st)) return 'bracket';
    if (/^\s*[■◆▼★☆◎□◇●○▶▷]\s*\S/.test(st)) return 'symbol';
    if (ind === 0 && reNumLine.test(st)) return 'numbered';
    return 'plain';
  };

  const isHeadingCandidate = (st: string, ind: number): boolean => {
    if (reBullet.test(st) || reOverviewBanner.test(st)) return false;
    if (reExplicitHeading.test(st)) return true;
    if (hasNumberedBulletSections && ind === 0 && reNumLine.test(st)) return true;
    return false;
  };

  const blockHasBulletsAhead = (startPos: number): boolean => {
    for (let j = startPos + 1; j < nonEmpty.length; j++) {
      const row = nonEmpty[j];
      if (row.isBlank) continue;
      if (reOverviewBanner.test(row.stripped) || isHeadingCandidate(row.stripped, row.indent)) break;
      if (reBullet.test(row.stripped) || reIndentedNum.test(row.stripped) || row.indent >= 2) return true;
      if (hasExplicitHeadings && reNumLine.test(row.stripped)) return true;
    }
    return false;
  };

  const blockHasSiblingSubheadingAhead = (startPos: number): boolean => {
    let sawBullet = false;
    for (let p2 = startPos + 1; p2 < nonEmpty.length; p2++) {
      const r2 = nonEmpty[p2];
      if (r2.isBlank) continue;
      if (reOverviewBanner.test(r2.stripped) || isHeadingCandidate(r2.stripped, r2.indent)) break;
      const isB2 =
        reBullet.test(r2.stripped) ||
        reIndentedNum.test(r2.stripped) ||
        r2.indent >= 2 ||
        (hasExplicitHeadings && reNumLine.test(r2.stripped));
      if (isB2) {
        sawBullet = true;
        continue;
      }
      if (sawBullet) {
        for (let p3 = p2 + 1; p3 < nonEmpty.length; p3++) {
          const r3 = nonEmpty[p3];
          if (r3.isBlank) break;
          if (reBullet.test(r3.stripped) || reIndentedNum.test(r3.stripped) || (r2.indent === 0 && r3.indent >= 2)) {
            return true;
          }
          break;
        }
      }
    }
    return false;
  };

  let groups: AiThemeGroup[] = [];
  let curGroup: AiThemeGroup | null = null;
  let inMetaSection = false;

  for (let pos = 0; pos < nonEmpty.length; pos++) {
    const { stripped: st, indent, isBlank } = nonEmpty[pos];
    if (isBlank) continue;

    let nextIsBullet = false;
    for (let j = pos + 1; j < nonEmpty.length; j++) {
      if (nonEmpty[j].isBlank) break;
      if (
        reBullet.test(nonEmpty[j].stripped) ||
        reIndentedNum.test(nonEmpty[j].stripped) ||
        (indent === 0 && nonEmpty[j].indent >= 2)
      ) {
        nextIsBullet = true;
      }
      break;
    }

    const mB = st.match(reBullet);
    const mIndNum = st.match(reIndentedNum);
    const mNum = st.match(reNumLine);
    const isOverview = !mB && reOverviewBanner.test(st);
    const isExpHead = !mB && !isOverview && isHeadingCandidate(st, indent);

    if (isOverview) {
      curGroup = null;
      continue;
    }

    if (!mB && st.length <= 40 && reMetaHeading.test(st) && !reLetteredOrNumberedHead.test(st)) {
      inMetaSection = true;
      curGroup = null;
      continue;
    }

    if (inMetaSection) {
      if (groups.length >= 2) continue;
      if (isExpHead || (!mB && !mIndNum && nextIsBullet)) {
        inMetaSection = false;
      } else {
        continue;
      }
    }

    if (isExpHead) {
      curGroup = {
        title: st,
        parentTitle: '',
        headingKind: getHeadingKind(st, indent),
        description: '',
        isExplicit: true,
        key: normalizeAiThemeKey(st),
        items: [],
      };
      groups.push(curGroup);
      continue;
    }

    if (
      curGroup &&
      curGroup.isExplicit &&
      curGroup.items.length === 0 &&
      !mB &&
      !mIndNum &&
      !(hasExplicitHeadings && mNum) &&
      blockHasBulletsAhead(pos) &&
      !(nextIsBullet && blockHasSiblingSubheadingAhead(pos))
    ) {
      curGroup.description = curGroup.description ? `${curGroup.description}\n${st}` : st;
      continue;
    }

    if (!mB && !mIndNum && nextIsBullet) {
      curGroup = {
        title: st,
        parentTitle: '',
        headingKind: 'plain',
        description: '',
        isExplicit: false,
        key: normalizeAiThemeKey(st),
        items: [],
      };
      groups.push(curGroup);
      continue;
    }

    if (mB) {
      const itemTxt = mB[1].trim();
      if (!curGroup) {
        curGroup = { title: '', parentTitle: '', headingKind: 'plain', description: '', isExplicit: false, key: '__flat__', items: [] };
        groups.push(curGroup);
      }
      if (itemTxt) curGroup.items.push(itemTxt);
      continue;
    }

    if (mIndNum) {
      const itemTxt = mIndNum[1].trim();
      if (!curGroup) {
        curGroup = { title: '', parentTitle: '', headingKind: 'plain', description: '', isExplicit: false, key: '__flat__', items: [] };
        groups.push(curGroup);
      }
      if (itemTxt) curGroup.items.push(itemTxt);
      continue;
    }

    if (mNum && hasExplicitHeadings && curGroup) {
      const itemTxt = mNum[1].trim();
      if (itemTxt) curGroup.items.push(itemTxt);
      continue;
    }

    if (mNum && !hasExplicitHeadings) {
      const itemTxt = mNum[1].trim();
      if (!curGroup) {
        curGroup = { title: '', parentTitle: '', headingKind: 'plain', description: '', isExplicit: false, key: '__flat__', items: [] };
        groups.push(curGroup);
      }
      if (itemTxt) curGroup.items.push(itemTxt);
      continue;
    }

    if (indent >= 1 && curGroup) {
      const cItems = splitCommaThemeItems(st);
      if (cItems.length > 0) curGroup.items.push(...cItems);
      else curGroup.items.push(st);
      continue;
    }

    if (curGroup && curGroup.title) {
      const cItems = splitCommaThemeItems(st);
      if (cItems.length > 0) curGroup.items.push(...cItems);
      else curGroup.items.push(st);
      continue;
    }
  }

  let pendingParent: { idx: number; hk: string; title: string } | null = null;
  const parentHasChild = new Set<number>();
  groups.forEach((g, gIdx) => {
    const hk = g.headingKind || 'plain';
    if (g.items.length === 0 && g.title) {
      if (!pendingParent || hk === 'lettered' || hk === 'h1' || hk === pendingParent.hk) {
        pendingParent = { idx: gIdx, hk, title: g.title };
      }
      return;
    }
    if (pendingParent && g.items.length > 0) {
      const isChild =
        !g.isExplicit ||
        ((pendingParent.hk === 'lettered' || pendingParent.hk === 'h1') &&
          (hk === 'plain' || hk === 'numbered' || hk === 'bracket' || hk === 'symbol' || hk === 'h2'));
      if (isChild) {
        if (!g.parentTitle) g.parentTitle = pendingParent.title;
        parentHasChild.add(pendingParent.idx);
      } else if (hk === 'lettered' || hk === 'h1' || hk === pendingParent.hk) {
        pendingParent = null;
      }
    }
  });

  const itemGroups = groups.filter((g) => g.items.length > 0);
  const itemGroupKeys = new Set(itemGroups.map((g) => g.key));
  if (itemGroups.length > 0) {
    const hasH2 = itemGroups.some((g) => /^#{2,}\s/.test(g.title));
    const dropAllEmpty =
      itemGroups.length >= 2 || (itemGroups.length === 1 && itemGroups[0].items.length >= 2);
    groups = groups.filter((g, gIdx) => {
      if (g.items.length === 0) {
        if (dropAllEmpty) return false;
        if (parentHasChild.has(gIdx)) return false;
        if (itemGroupKeys.has(g.key)) return false;
        if (hasH2 && /^#\s/.test(g.title)) return false;
        if (/(?:一覧|全\d+|カテゴリー|カテゴリ)/.test(g.title)) return false;
      }
      return true;
    });
  }

  if (groups.length >= 2) return groups;
  if (groups.length === 1 && groups[0].items.length >= 2) return groups;

  const flatCommaItems: string[] = [];
  for (const row of nonEmpty) {
    if (row.isBlank) continue;
    const cItems = splitCommaThemeItems(row.stripped);
    if (cItems.length > 0) flatCommaItems.push(...cItems);
  }
  if (flatCommaItems.length >= 2) {
    return [{ title: '', parentTitle: '', headingKind: 'plain', description: '', isExplicit: false, key: '__flat__', items: flatCommaItems }];
  }

  return [];
}

export function formatFirstAutoThemePreview(groups: AiThemeGroup[]): string {
  if (!groups.length) return '';
  const g = groups[0];
  if (g.items.length > 0) {
    const parts = [`・${g.items[0]}`];
    const ctx: string[] = [];
    if (g.parentTitle) ctx.push(`親カテゴリ: ${g.parentTitle}`);
    if (g.title) ctx.push(`${g.parentTitle ? 'サブテーマ' : 'カテゴリ'}: ${g.title}`);
    if (ctx.length > 0) parts.push(`（${ctx.join(' ／ ')}）`);
    if (g.description) parts.push(g.description);
    return parts.join('\n');
  }
  return g.parentTitle ? `${g.parentTitle}\n${g.title}` : g.title;
}

export function normalizeAutoDeleteUnit(raw?: string): AutoDeleteTimeUnit {
  const s = String(raw || '').trim().toLowerCase();
  if (s.includes('秒') || s === 's' || s === 'sec' || s === 'secs' || s === 'second' || s === 'seconds') return '秒';
  if (s.includes('時間') || s === 'h' || s === 'hr' || s === 'hrs' || s === 'hour' || s === 'hours') return '時間';
  return '分';
}

export function normalizeAutoDeleteRule(raw?: Partial<AutoDeleteRuleConfig>): AutoDeleteRuleConfig {
  const minRaw = Number(raw?.minTime ?? 30);
  const maxRaw = Number(raw?.maxTime ?? 60);
  const safeMin = Number.isFinite(minRaw) && minRaw > 0 ? minRaw : 30;
  const safeMax = Number.isFinite(maxRaw) && maxRaw > 0 ? maxRaw : safeMin;
  const minTime = Math.min(safeMin, safeMax);
  const maxTime = Math.max(safeMin, safeMax);
  const maxCountRaw = Number(raw?.maxCountPerRun ?? 0);
  return {
    enabled: Boolean(raw?.enabled),
    minTime,
    maxTime,
    maxCountPerRun: Number.isFinite(maxCountRaw) && maxCountRaw > 0 ? Math.floor(maxCountRaw) : 0,
    unit: normalizeAutoDeleteUnit(raw?.unit),
  };
}

export function createDefaultAutoDeleteConfig(
  override?: Partial<AccountAutoDeleteConfig>
): AccountAutoDeleteConfig {
  return {
    fixed: normalizeAutoDeleteRule(override?.fixed),
    ai: normalizeAutoDeleteRule(override?.ai),
  };
}

export function formatAutoDeleteRuleSpec(rule?: Partial<AutoDeleteRuleConfig>): string {
  if (!rule || !rule.enabled) return '';
  const norm = normalizeAutoDeleteRule(rule);
  if (norm.minTime === norm.maxTime) {
    return `${norm.minTime}${norm.unit}`;
  }
  return `${norm.minTime}〜${norm.maxTime}${norm.unit}`;
}

export function formatAutoDeleteSummaryText(cfg?: Partial<AccountAutoDeleteConfig>): string {
  const full = createDefaultAutoDeleteConfig(cfg);
  const fmtOne = (label: string, r: AutoDeleteRuleConfig) => {
    if (!r.enabled) return `${label}: OFF`;
    const spec = formatAutoDeleteRuleSpec(r);
    const cap = r.maxCountPerRun > 0 ? `・最大${r.maxCountPerRun}件/回` : '・全件';
    return `${label}: ON(${spec}${cap})`;
  };
  return `${fmtOne('固定', full.fixed)} / ${fmtOne('AI', full.ai)}`;
}

