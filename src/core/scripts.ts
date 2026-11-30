/**
 * Complex script & bidirectional (RTL/LTR) detection and OOXML font-slot helpers.
 * Supports Arabic, Hebrew, Devanagari, and CJK scripts.
 */

export type ScriptKind = 'latin' | 'arabic' | 'hebrew' | 'devanagari' | 'cjk';

const RE_ARABIC = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;
const RE_HEBREW = /[\u0590-\u05FF\uFB1D-\uFB4F]/;
const RE_DEVANAGARI = /[\u0900-\u097F]/;
const RE_CJK = /[\u4E00-\u9FFF\u3040-\u309F\u30A0-\u30FF\uAC00-\uD7AF]/;

export interface ScriptProfile {
  script: ScriptKind;
  dir: 'ltr' | 'rtl';
  langTag: string;
  bidiLangTag?: string;
  eastAsiaLangTag?: string;
  csFont?: string;
  eastAsiaFont?: string;
}

export function detectScript(text: string): ScriptKind {
  if (!text) return 'latin';
  let arabic = 0;
  let hebrew = 0;
  let devanagari = 0;
  let cjk = 0;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (RE_ARABIC.test(ch)) arabic++;
    else if (RE_HEBREW.test(ch)) hebrew++;
    else if (RE_DEVANAGARI.test(ch)) devanagari++;
    else if (RE_CJK.test(ch)) cjk++;
  }

  const max = Math.max(arabic, hebrew, devanagari, cjk);
  if (max === 0) return 'latin';
  if (arabic === max) return 'arabic';
  if (hebrew === max) return 'hebrew';
  if (devanagari === max) return 'devanagari';
  return 'cjk';
}

export function isRtlText(text: string): boolean {
  const script = detectScript(text);
  return script === 'arabic' || script === 'hebrew';
}

export function getScriptProfile(text: string, explicitLang?: string): ScriptProfile {
  const langLower = explicitLang?.toLowerCase();

  if (langLower?.startsWith('ar') || langLower?.startsWith('ur') || langLower?.startsWith('fa')) {
    return {
      script: 'arabic',
      dir: 'rtl',
      langTag: explicitLang || 'ar-SA',
      bidiLangTag: explicitLang || 'ar-SA',
      csFont: 'Tahoma',
    };
  }
  if (langLower?.startsWith('he') || langLower?.startsWith('iw')) {
    return {
      script: 'hebrew',
      dir: 'rtl',
      langTag: explicitLang || 'he-IL',
      bidiLangTag: explicitLang || 'he-IL',
      csFont: 'Arial',
    };
  }
  if (langLower?.startsWith('hi') || langLower?.startsWith('mr') || langLower?.startsWith('ne')) {
    return {
      script: 'devanagari',
      dir: 'ltr',
      langTag: explicitLang || 'hi-IN',
      bidiLangTag: explicitLang || 'hi-IN',
      csFont: 'Nirmala UI',
    };
  }
  if (langLower?.startsWith('zh') || langLower?.startsWith('ja') || langLower?.startsWith('ko')) {
    return {
      script: 'cjk',
      dir: 'ltr',
      langTag: explicitLang || 'zh-CN',
      eastAsiaLangTag: explicitLang || 'zh-CN',
      eastAsiaFont: langLower.startsWith('ja')
        ? 'Yu Gothic'
        : langLower.startsWith('ko')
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
