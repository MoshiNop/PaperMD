import {
  AlignmentType,
  type ICharacterStyleOptions,
  type ILevelsOptions,
  type INumberingOptions,
  type IParagraphStyleOptions,
  type IStylesOptions,
  LevelFormat,
  UnderlineType,
} from 'docx';
import { buildFontObject, type ScriptProfile } from './scripts';
import { defaultTheme, parseLengthToTwips, resolveTheme } from './themes';
import type { IMarkdownStyle, IMarkdownTheme, IMarkdownToken, ThemePresetName } from './types';

export const classes = {
  // Paragraph styles
  Space: 'MdSpace',
  Code: 'MdCode',
  Hr: 'MdHr',
  Blockquote: 'MdBlockquote',
  Html: 'MdHtml',
  Def: 'MdDef',
  Paragraph: 'MdParagraph',
  Text: 'MdText',
  Footnote: 'MdFootnote',
  ListItem: 'MdListItem',
  Table: 'MdTable',
  TableHeader: 'MdTableHeader',
  TableCell: 'MdTableCell',
  Heading1: 'MdHeading1',
  Heading2: 'MdHeading2',
  Heading3: 'MdHeading3',
  Heading4: 'MdHeading4',
  Heading5: 'MdHeading5',
  Heading6: 'MdHeading6',
  // Character styles
  Tag: 'MdTag',
  Link: 'MdLink',
  Strong: 'MdStrong',
  Em: 'MdEm',
  Codespan: 'MdCodespan',
  Del: 'MdDel',
  Br: 'MdBr',
  // PaperMD semantic styles
  Title: 'Title',
  Subtitle: 'Subtitle',
  Quote: 'Quote',
  Caption: 'Caption',
  FootnoteText: 'FootnoteText',
  TocHeading: 'TOCHeading',
  DefinitionTerm: 'MdDefinitionTerm',
  DefinitionDesc: 'MdDefinitionDesc',
} as const;

function makeNumbering(level: number, start = 1): ILevelsOptions {
  const leftIndent = 720 * (level + 1);
  return {
    level,
    start: level === 0 ? start : 1,
    format:
      level <= 2
        ? LevelFormat.DECIMAL
        : level % 2 === 1
          ? LevelFormat.LOWER_LETTER
          : LevelFormat.LOWER_ROMAN,
    text: level < 1 ? '%1.' : level < 2 ? '%1.%2.' : level < 3 ? '%1.%2.%3.' : `%${level + 1})`,
    alignment: AlignmentType.START,
    style: {
      paragraph: {
        indent: { left: leftIndent, hanging: 360 },
      },
    },
  };
}

function makeBullet(level: number, charset: string): ILevelsOptions {
  const leftIndent = 720 * (level + 1);
  return {
    level,
    format: LevelFormat.BULLET,
    text: charset,
    alignment: AlignmentType.START,
    style: {
      paragraph: {
        indent: { left: leftIndent, hanging: 360 },
      },
    },
  };
}

export function createNumberingConfig(customStarts?: ReadonlyArray<number>): INumberingOptions {
  const config: Writeable<INumberingOptions['config']> = [
    {
      reference: 'numbering-points',
      levels: [0, 1, 2, 3, 4, 5, 6, 7, 8].map((lvl) => makeNumbering(lvl, 1)),
    },
    {
      reference: 'bullet-points',
      levels: [
        makeBullet(0, '\u2022'),
        makeBullet(1, '\u25E6'),
        makeBullet(2, '\u25AA'),
        makeBullet(3, '\u25B8'),
        makeBullet(4, '\u25C6'),
        makeBullet(5, '\u25CF'),
        makeBullet(6, '\u25A1'),
        makeBullet(7, '\u2022'),
        makeBullet(8, '\u25E6'),
      ],
    },
  ];

  if (customStarts && customStarts.length > 0) {
    const seen = new Set<number>();
    for (const raw of customStarts) {
      const s = Math.floor(raw);
      if (Number.isFinite(s) && s > 0 && s !== 1 && !seen.has(s)) {
        seen.add(s);
        config.push({
          reference: `numbering-start-${s}`,
          levels: [0, 1, 2, 3, 4, 5, 6, 7, 8].map((lvl) => makeNumbering(lvl, lvl === 0 ? s : 1)),
        });
      }
    }
  }

  return { config };
}

type Writeable<T> = { -readonly [P in keyof T]: T[P] };

function mapBodyAlignment(
  align?: 'left' | 'center' | 'right' | 'justify',
): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  switch (align) {
    case 'left':
      return AlignmentType.LEFT;
    case 'center':
      return AlignmentType.CENTER;
    case 'right':
      return AlignmentType.RIGHT;
    case 'justify':
      return AlignmentType.BOTH;
    default:
      return undefined;
  }
}

export const numbering: INumberingOptions = createNumberingConfig();

export function createDefaultStyle(
  theme: Partial<IMarkdownTheme>,
  scriptProfile?: ScriptProfile,
  preset: ThemePresetName = 'default',
): NonNullable<IStylesOptions['default']> {
  const merged = resolveTheme(theme, preset);
  const bodyFont = buildFontObject(
    merged.bodyFont,
    merged.csFont ?? scriptProfile?.csFont,
    merged.eastAsiaFont ?? scriptProfile?.eastAsiaFont,
  );
  const headingFont = buildFontObject(
    merged.headingFont ?? merged.bodyFont,
    merged.csFont ?? scriptProfile?.csFont,
    merged.eastAsiaFont ?? scriptProfile?.eastAsiaFont,
  );

  const langObj = scriptProfile
    ? {
        value: scriptProfile.langTag,
        bidi: scriptProfile.bidiLangTag,
        eastAsia: scriptProfile.eastAsiaLangTag,
      }
    : undefined;

  return {
    document: {
      run: {
        size: (merged.bodySize ?? 12) * 2,
        font: bodyFont,
        color: merged.bodyColor,
        language: langObj,
      },
      paragraph: {
        spacing: {
          line: Math.round((merged.lineSpacing ?? 1.0) * 240),
          lineRule: 'auto',
        },
      },
    },
    title: {
      run: {
        font: headingFont,
        size: Math.round((merged.heading1Size + 6) * 2),
        bold: true,
        color: merged.heading1,
      },
      paragraph: {
        spacing: { before: 120, after: 120 },
      },
    },
    hyperlink: {
      run: {
        color: merged.link,
        underline: merged.linkUnderline ? { type: UnderlineType.SINGLE } : undefined,
      },
    },
    heading1: {
      run: {
        font: headingFont,
        size: merged.heading1Size * 2,
        bold: true,
        color: merged.heading1,
      },
      paragraph: {
        spacing: { before: 480, after: 240 },
        keepNext: true,
        outlineLevel: 0,
        ...(merged.heading1PageBreakBefore ? { pageBreakBefore: true } : {}),
      },
    },
    heading2: {
      run: {
        font: headingFont,
        size: merged.heading2Size * 2,
        bold: true,
        color: merged.heading2,
      },
      paragraph: {
        spacing: { before: 400, after: 200 },
        keepNext: true,
        outlineLevel: 1,
      },
    },
    heading3: {
      run: {
        font: headingFont,
        size: merged.heading3Size * 2,
        bold: true,
        color: merged.heading3,
      },
      paragraph: {
        spacing: { before: 320, after: 160 },
        keepNext: true,
        outlineLevel: 2,
      },
    },
    heading4: {
      run: {
        font: headingFont,
        size: merged.heading4Size * 2,
        bold: true,
        color: merged.heading4,
      },
      paragraph: {
        spacing: { before: 280, after: 140 },
        keepNext: true,
        outlineLevel: 3,
      },
    },
    heading5: {
      run: {
        font: headingFont,
        size: merged.heading5Size * 2,
        bold: true,
        italics: true,
        color: merged.heading5,
      },
      paragraph: {
        spacing: { before: 240, after: 120 },
        keepNext: true,
        outlineLevel: 4,
      },
    },
    heading6: {
      run: {
        font: headingFont,
        size: merged.heading6Size * 2,
        bold: false,
        italics: true,
        color: merged.heading6,
      },
      paragraph: {
        spacing: { before: 240, after: 120 },
        keepNext: true,
        outlineLevel: 5,
      },
    },
    strong: {
      run: { bold: true },
    },
    listParagraph: {
      paragraph: {
        spacing: { before: 60, after: 60 },
      },
    },
    footnoteReference: {
      run: {
        superScript: true,
      },
    },
    footnoteText: {
      run: {
        size: Math.max(16, ((merged.bodySize ?? 12) - 2) * 2),
        font: bodyFont,
      },
      paragraph: {
        spacing: { before: 40, after: 40 },
      },
    },
    footnoteTextChar: {
      run: {
        size: Math.max(16, ((merged.bodySize ?? 12) - 2) * 2),
      },
    },
  };
}

export const defaultStyle = createDefaultStyle(defaultTheme);

export function createMarkdownStyle(
  _theme: Partial<IMarkdownTheme>,
  scriptProfile?: ScriptProfile,
  preset: ThemePresetName = 'default',
): Record<IMarkdownToken, IMarkdownStyle> {
  const theme = resolveTheme(_theme, preset);
  const codeFont = theme.codeFont || 'Courier New';
  const headingFont = buildFontObject(
    theme.headingFont,
    theme.csFont ?? scriptProfile?.csFont,
    theme.eastAsiaFont ?? scriptProfile?.eastAsiaFont,
  );
  const blockquoteFont = buildFontObject(
    theme.blockquoteFont,
    theme.csFont ?? scriptProfile?.csFont,
    theme.eastAsiaFont ?? scriptProfile?.eastAsiaFont,
  );

  const spaceTwips = Math.round((theme.spaceSize ?? 6) * 10);
  const paraSpacingTwips = Math.round((theme.spaceSize ?? 6) * 20);
  const bodyAlignment = mapBodyAlignment(theme.bodyAlign);
  const bodyFirstLineIndent =
    theme.firstLineIndent != null && theme.firstLineIndent !== ''
      ? { firstLine: Math.max(0, parseLengthToTwips(theme.firstLineIndent)) }
      : undefined;

  return {
    space: {
      className: classes.Space,
      paragraph: {
        spacing: { before: spaceTwips, after: spaceTwips },
      },
    },
    code: {
      className: classes.Code,
      name: 'Code',
      run: {
        font: codeFont,
        size: theme.codeSize * 2,
        color: theme.code,
      },
      paragraph: {
        shading: { fill: theme.codeBackground },
        border: {
          top: { style: 'single', size: 4, color: theme.border, space: 6 },
          bottom: { style: 'single', size: 4, color: theme.border, space: 6 },
          left: { style: 'single', size: 4, color: theme.border, space: 8 },
          right: { style: 'single', size: 4, color: theme.border, space: 8 },
        },
        spacing: { before: 160, after: 160, line: 260, lineRule: 'auto' },
      },
    },
    hr: {
      className: classes.Hr,
      paragraph: {
        border: {
          bottom: { style: 'single', size: 6, color: theme.hr, space: 1 },
        },
        spacing: { before: 240, after: 240 },
      },
    },
    blockquote: {
      className: classes.Blockquote,
      name: 'Quote',
      run: {
        font: blockquoteFont,
        color: theme.blockquote,
        italics: true,
      },
      paragraph: {
        shading: { fill: theme.blockquoteBackground },
        border: {
          left: { style: 'single', size: 20, color: theme.blockquote, space: 12 },
        },
        indent: { left: 360 },
        spacing: { before: 180, after: 180 },
      },
    },
    html: {
      className: classes.Html,
      run: {
        font: codeFont,
        color: theme.html,
      },
    },
    def: {
      className: classes.Def,
      paragraph: {
        indent: { left: 720, hanging: 360 },
      },
    },
    paragraph: {
      className: classes.Paragraph,
      paragraph: {
        spacing: { before: paraSpacingTwips, after: paraSpacingTwips },
        ...(bodyAlignment ? { alignment: bodyAlignment } : {}),
        ...(bodyFirstLineIndent ? { indent: bodyFirstLineIndent } : {}),
      },
    },
    text: {
      className: classes.Text,
    },
    footnote: {
      className: classes.Footnote,
      name: 'Footnote Text',
      run: {
        size: Math.max(16, ((theme.bodySize ?? 12) - 2) * 2),
      },
      paragraph: {
        spacing: { before: 40, after: 40 },
      },
    },
    listItem: {
      className: classes.ListItem,
      paragraph: {
        indent: { left: 720, hanging: 360 },
        spacing: { before: 60, after: 60 },
      },
    },
    table: {
      className: classes.Table,
      paragraph: {
        spacing: { before: 60, after: 60 },
      },
    },
    tableHeader: {
      className: classes.TableHeader,
      properties: {
        shading: { fill: theme.tableHeaderBackground },
      },
      run: { bold: true },
    },
    tableCell: {
      className: classes.TableCell,
    },
    heading1: {
      className: classes.Heading1,
      basedOn: 'Heading1',
      run: {
        font: headingFont,
        size: theme.heading1Size * 2,
        bold: true,
        color: theme.heading1,
      },
      paragraph: {
        spacing: { before: 480, after: 240 },
        keepNext: true,
        outlineLevel: 0,
        ...(theme.heading1PageBreakBefore ? { pageBreakBefore: true } : {}),
      },
    },
    heading2: {
      className: classes.Heading2,
      basedOn: 'Heading2',
      run: {
        font: headingFont,
        size: theme.heading2Size * 2,
        bold: true,
        color: theme.heading2,
      },
      paragraph: {
        spacing: { before: 400, after: 200 },
        keepNext: true,
        outlineLevel: 1,
      },
    },
    heading3: {
      className: classes.Heading3,
      basedOn: 'Heading3',
      run: {
        font: headingFont,
        size: theme.heading3Size * 2,
        bold: true,
        color: theme.heading3,
      },
      paragraph: {
        spacing: { before: 320, after: 160 },
        keepNext: true,
        outlineLevel: 2,
      },
    },
    heading4: {
      className: classes.Heading4,
      basedOn: 'Heading4',
      run: {
        font: headingFont,
        size: theme.heading4Size * 2,
        bold: true,
        color: theme.heading4,
      },
      paragraph: {
        spacing: { before: 280, after: 140 },
        keepNext: true,
        outlineLevel: 3,
      },
    },
    heading5: {
      className: classes.Heading5,
      basedOn: 'Heading5',
      run: {
        font: headingFont,
        size: theme.heading5Size * 2,
        bold: true,
        italics: true,
        color: theme.heading5,
      },
      paragraph: {
        spacing: { before: 240, after: 120 },
        keepNext: true,
        outlineLevel: 4,
      },
    },
    heading6: {
      className: classes.Heading6,
      basedOn: 'Heading6',
      run: {
        font: headingFont,
        size: theme.heading6Size * 2,
        bold: false,
        italics: true,
        color: theme.heading6,
      },
      paragraph: {
        spacing: { before: 240, after: 120 },
        keepNext: true,
        outlineLevel: 5,
      },
    },
    tag: {
      inline: true,
      className: classes.Tag,
      run: {
        font: codeFont,
        color: theme.tag,
      },
    },
    link: {
      inline: true,
      className: classes.Link,
      basedOn: 'Hyperlink',
      run: {
        color: theme.link,
        underline: theme.linkUnderline ? { type: UnderlineType.SINGLE } : undefined,
      },
    },
    strong: {
      inline: true,
      className: classes.Strong,
      run: { bold: true },
    },
    em: {
      inline: true,
      className: classes.Em,
      run: { italics: true },
    },
    codespan: {
      inline: true,
      className: classes.Codespan,
      run: {
        font: codeFont,
        color: theme.codespan,
        shading: { fill: theme.codeBackground },
      },
    },
    del: {
      inline: true,
      className: classes.Del,
      run: {
        strike: true,
        color: theme.del,
      },
    },
    br: {
      inline: true,
      className: classes.Br,
    },
  };
}

export const markdown: Record<IMarkdownToken, IMarkdownStyle> = createMarkdownStyle({});

export interface CreateDocumentStyleOptions {
  theme?: Partial<IMarkdownTheme>;
  preset?: ThemePresetName;
  scriptProfile?: ScriptProfile;
}

/**
 * Build a fresh, isolated IStylesOptions object for one Document conversion.
 * Includes both real Word semantic styles (Title, Subtitle, Quote, Caption, Code,
 * Heading1..6, Hyperlink, FootnoteText) and PaperMD Md* styles.
 */
export function createDocumentStyle({
  theme,
  preset = 'default',
  scriptProfile,
}: CreateDocumentStyleOptions = {}): IStylesOptions {
  const mergedTheme = resolveTheme(theme, preset);
  const markdownTheme = createMarkdownStyle(mergedTheme, scriptProfile, preset);
  const defaults = createDefaultStyle(mergedTheme, scriptProfile, preset);
  const paragraphStyles: IParagraphStyleOptions[] = [];
  const characterStyles: ICharacterStyleOptions[] = [];

  const bodyFont = buildFontObject(
    mergedTheme.bodyFont,
    mergedTheme.csFont ?? scriptProfile?.csFont,
    mergedTheme.eastAsiaFont ?? scriptProfile?.eastAsiaFont,
  );
  const headingFont = buildFontObject(
    mergedTheme.headingFont ?? mergedTheme.bodyFont,
    mergedTheme.csFont ?? scriptProfile?.csFont,
    mergedTheme.eastAsiaFont ?? scriptProfile?.eastAsiaFont,
  );

  // Additional Word semantic paragraph styles (Title, Subtitle, Caption, Quote, DefinitionList)
  paragraphStyles.push(
    {
      id: classes.Subtitle,
      name: 'Subtitle',
      basedOn: 'Normal',
      next: 'Normal',
      quickFormat: true,
      run: {
        font: headingFont,
        size: Math.round((mergedTheme.heading2Size - 1) * 2),
        color: mergedTheme.blockquote,
        italics: true,
      },
      paragraph: {
        spacing: { before: 40, after: 200 },
      },
    },
    {
      id: classes.Caption,
      name: 'Caption',
      basedOn: 'Normal',
      next: 'Normal',
      quickFormat: true,
      run: {
        font: bodyFont,
        size: Math.max(18, ((mergedTheme.bodySize ?? 12) - 2) * 2),
        italics: true,
        color: mergedTheme.blockquote,
      },
      paragraph: {
        spacing: { before: 80, after: 160 },
        alignment: AlignmentType.CENTER,
      },
    },
    {
      id: classes.Quote,
      name: 'Quote',
      basedOn: 'Normal',
      next: 'Normal',
      quickFormat: true,
      run: {
        font: buildFontObject(
          mergedTheme.blockquoteFont ?? mergedTheme.bodyFont,
          mergedTheme.csFont ?? scriptProfile?.csFont,
          mergedTheme.eastAsiaFont ?? scriptProfile?.eastAsiaFont,
        ),
        color: mergedTheme.blockquote,
        italics: true,
      },
      paragraph: {
        shading: { fill: mergedTheme.blockquoteBackground },
        border: {
          left: { style: 'single', size: 20, color: mergedTheme.blockquote, space: 12 },
        },
        indent: { left: 360 },
        spacing: { before: 160, after: 160 },
      },
    },
    {
      id: classes.DefinitionTerm,
      name: 'Definition Term',
      basedOn: 'Normal',
      next: classes.DefinitionDesc,
      quickFormat: true,
      run: { bold: true, font: bodyFont },
      paragraph: { spacing: { before: 120, after: 40 }, keepNext: true },
    },
    {
      id: classes.DefinitionDesc,
      name: 'Definition Description',
      basedOn: 'Normal',
      next: 'Normal',
      quickFormat: true,
      run: { font: bodyFont },
      paragraph: { indent: { left: 480 }, spacing: { before: 20, after: 100 } },
    },
  );

  for (const key of Object.keys(markdownTheme) as IMarkdownToken[]) {
    const style = markdownTheme[key];
    if (!style) continue;
    const {
      className,
      name,
      run,
      inline,
      paragraph,
      basedOn = 'Normal',
      next = 'Normal',
      quickFormat = true,
    } = style;

    if (inline) {
      characterStyles.push({
        id: className,
        name: name || className,
        basedOn,
        next,
        quickFormat,
        run,
      });
    } else {
      paragraphStyles.push({
        id: className,
        name: name || className,
        basedOn,
        next,
        quickFormat,
        run,
        paragraph,
      });
    }
  }

  return {
    default: defaults,
    paragraphStyles,
    characterStyles,
  };
}

/**
 * Default `styles` export.
 * Note: PaperMD clones style configs inside every MarkdownDocx instance so
 * mutating this object in one call never leaks across isolated runs.
 */
export const styles = {
  colors: { ...defaultTheme },
  themes: { ...defaultTheme },
  classes,
  default: defaultStyle,
  markdown,
  numbering,
};

export const colors = styles.colors;
