/**
 * Complex script & bidirectional (RTL/LTR) detection, XML sanitization,
 * and OOXML font-slot helpers.
 * Supports Arabic, Hebrew, Devanagari, and CJK scripts while treating all
 * other scripts naturally as standard LTR ('latin').
 */

export type ScriptKind = 'latin' | 'arabic' | 'hebrew' | 'devanagari' | 'cjk';

const RE_ARABIC = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;
const RE_HEBREW = /[\u0590-\u05FF\uFB1D-\uFB4F]/;
const RE_DEVANAGARI = /[\u0900-\u097F]/;
const RE_LATIN_LTR = /[A-Za-z\u00C0-\u024F\u0370-\u04FF\u0980-\u0E7F]/;
const RE_CJK =
  /[\u3400-\u4DBF\u4E00-\u9FFF\u3040-\u309F\u30A0-\u30FF\uAC00-\uD7AF\u{20000}-\u{2FA1F}]/u;

// XML 1.0 illegal control characters (excludes \t=\x09, \n=\x0A, \r=\x0D) and noncharacters
// eslint-disable-next-line no-control-regex
const RE_ILLEGAL_XML_CHARS = /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g;
// Lone unpaired UTF-16 high or low surrogates (preserves valid surrogate pairs like emoji)
const RE_LONE_SURROGATES =
  /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;

export interface ScriptProfile {
  script: ScriptKind;
  dir: 'ltr' | 'rtl';
  langTag: string;
  bidiLangTag?: string;
  eastAsiaLangTag?: string;
  csFont?: string;
  eastAsiaFont?: string;
}

/**
 * Strip XML 1.0 illegal control characters and unpaired UTF-16 surrogates
 * while keeping \t, \n, \r, and valid astral plane surrogate pairs intact.
 */
export function sanitizeXmlText(text: string): string {
  if (!text) return '';
  return text.replace(RE_ILLEGAL_XML_CHARS, '').replace(RE_LONE_SURROGATES, '');
}

/**
 * Returns true if text contains ANY Arabic or Hebrew character (for run-level <w:rtl/>).
 */
export function hasRtlCharacters(text: string): boolean {
  if (!text) return false;
  return RE_ARABIC.test(text) || RE_HEBREW.test(text);
}

export function detectScript(text: string): ScriptKind {
  if (!text) return 'latin';
  let latin = 0;
  let arabic = 0;
  let hebrew = 0;
  let devanagari = 0;
  let cjk = 0;

  for (const ch of text) {
    if (RE_LATIN_LTR.test(ch)) latin++;
    else if (RE_ARABIC.test(ch)) arabic++;
    else if (RE_HEBREW.test(ch)) hebrew++;
    else if (RE_DEVANAGARI.test(ch)) devanagari++;
    else if (RE_CJK.test(ch)) cjk++;
  }

  if (latin > arabic + hebrew && latin > Math.max(devanagari, cjk)) {
    return 'latin';
  }

  const max = Math.max(arabic, hebrew, devanagari, cjk);
  if (max === 0) return 'latin';
  if (arabic === max) return 'arabic';
  if (hebrew === max) return 'hebrew';
  if (devanagari === max) return 'devanagari';
  return 'cjk';
}

export function isRtlText(text: string): boolean {
  if (!text) return false;
  let latin = 0;
  let arabic = 0;
  let hebrew = 0;
  let otherLtr = 0;
  let firstStrong: 'ltr' | 'rtl' | null = null;

  for (const ch of text) {
    if (RE_ARABIC.test(ch)) {
      arabic++;
      if (!firstStrong) firstStrong = 'rtl';
    } else if (RE_HEBREW.test(ch)) {
      hebrew++;
      if (!firstStrong) firstStrong = 'rtl';
    } else if (RE_LATIN_LTR.test(ch)) {
      latin++;
      if (!firstStrong) firstStrong = 'ltr';
    } else if (RE_DEVANAGARI.test(ch) || RE_CJK.test(ch)) {
      otherLtr++;
      if (!firstStrong) firstStrong = 'ltr';
    }
  }

  const rtl = arabic + hebrew;
  const ltr = latin + otherLtr;
  if (rtl === 0) return false;
  if (rtl >= ltr) return true;
  if (firstStrong === 'rtl' && rtl * 2 >= ltr) return true;
  return false;
}

function matchesLangTag(langLower: string | undefined, prefixes: ReadonlyArray<string>): boolean {
  if (!langLower) return false;
  return prefixes.some(
    (p) => langLower === p || langLower.startsWith(`${p}-`) || langLower.startsWith(`${p}_`),
  );
}

export function getScriptProfile(text: string, explicitLang?: string): ScriptProfile {
  const langLower = explicitLang?.trim().toLowerCase();

  if (matchesLangTag(langLower, ['ar', 'ur', 'fa'])) {
    return {
      script: 'arabic',
      dir: 'rtl',
      langTag: explicitLang || 'ar-SA',
      bidiLangTag: explicitLang || 'ar-SA',
      csFont: 'Tahoma',
    };
  }
  if (matchesLangTag(langLower, ['he', 'iw'])) {
    return {
      script: 'hebrew',
      dir: 'rtl',
      langTag: explicitLang || 'he-IL',
      bidiLangTag: explicitLang || 'he-IL',
      csFont: 'Arial',
    };
  }
  if (matchesLangTag(langLower, ['hi', 'mr', 'ne'])) {
    return {
      script: 'devanagari',
      dir: 'ltr',
      langTag: explicitLang || 'hi-IN',
      bidiLangTag: explicitLang || 'hi-IN',
      csFont: 'Nirmala UI',
    };
  }
  if (matchesLangTag(langLower, ['zh', 'ja', 'ko'])) {
    return {
      script: 'cjk',
      dir: 'ltr',
      langTag: explicitLang || 'zh-CN',
      eastAsiaLangTag: explicitLang || 'zh-CN',
      eastAsiaFont: matchesLangTag(langLower, ['ja'])
        ? 'Yu Gothic'
        : matchesLangTag(langLower, ['ko'])
          ? 'Malgun Gothic'
          : 'Microsoft YaHei',
    };
  }

  const detected = detectScript(text);
  switch (detected) {
    case 'arabic':
      return {
        script: 'arabic',
        dir: 'rtl',
        langTag: 'ar-SA',
        bidiLangTag: 'ar-SA',
        csFont: 'Tahoma',
      };
    case 'hebrew':
      return {
        script: 'hebrew',
        dir: 'rtl',
        langTag: 'he-IL',
        bidiLangTag: 'he-IL',
        csFont: 'Arial',
      };
    case 'devanagari':
      return {
        script: 'devanagari',
        dir: 'ltr',
        langTag: 'hi-IN',
        bidiLangTag: 'hi-IN',
        csFont: 'Nirmala UI',
      };
    case 'cjk':
      return {
        script: 'cjk',
        dir: 'ltr',
        langTag: 'zh-CN',
        eastAsiaLangTag: 'zh-CN',
        eastAsiaFont: 'Microsoft YaHei',
      };
    default:
      return {
        script: 'latin',
        dir: 'ltr',
        langTag: explicitLang || 'en-US',
      };
  }
}

export function buildFontObject(
  latinFont: string | undefined,
  csFont: string | undefined,
  eastAsiaFont: string | undefined,
):
  | string
  | {
      ascii?: string;
      hAnsi?: string;
      cs?: string;
      eastAsia?: string;
    }
  | undefined {
  if (!latinFont && !csFont && !eastAsiaFont) return undefined;
  if (!csFont && !eastAsiaFont) return latinFont;
  return {
    ascii: latinFont,
    hAnsi: latinFont,
    cs: csFont || latinFont,
    eastAsia: eastAsiaFont || latinFont,
  };
}
