export const HELP_FOOTER = `
For detailed option help:
  papermd help theme    All theme color/size properties and their defaults
  papermd help config   All config file options and their defaults
`;

export const THEME_HELP = `
PaperMD theme customization
───────────────────────────

Pass theme overrides as:
  -t '{"heading1":"2F5597","bodySize":14}'    inline JSON via flag
  -c config.json                              JSON or YAML file with "theme" key
  --preset academic                           built-in preset (default|academic|report|minimal)

All color values are HEX strings WITHOUT the # prefix.
Size values are in points.

COLORS (hex, no #)             DEFAULT    DESCRIPTION
  heading1                     2F5597     H1 heading color
  heading2                     5B9BD5     H2 heading color
  heading3                     44546A     H3 heading color
  heading4                     44546A     H4 heading color
  heading5                     44546A     H5 heading color
  heading6                     44546A     H6 heading color
  link                         0563C1     Hyperlink color
  code                         032F62     Fenced code block text color
  codespan                     70AD47     Inline code text color
  codeBackground               f6f6f7     Code block background
  blockquote                   666666     Blockquote text color
  blockquoteBackground         F9F9F9     Blockquote background
  del                          FF0000     Strikethrough text color
  hr                           D9D9D9     Horizontal rule color
  html                         4472C4     Inline HTML color
  tag                          ED7D31     Tag color
  border                       A5A5A5     Table border color
  tableHeaderBackground        F2F2F2     Table header background
  tableBandedRowBackground     (unset)    Alternating table row shading
  bodyColor                    (unset)    Default body text color

SIZES & SPACING                DEFAULT    DESCRIPTION
  heading1Size                 18         H1 font size (pt)
  heading2Size                 16         H2 font size (pt)
  heading3Size                 14         H3 font size (pt)
  heading4Size                 13         H4 font size (pt)
  heading5Size                 12         H5 font size (pt)
  heading6Size                 12         H6 font size (pt)
  bodySize                     12         Body text font size (pt)
  codeSize                     11         Code block font size (pt)
  spaceSize                    6          Paragraph spacing (pt)
  lineSpacing                  1.0        Line spacing multiplier (1.0 = single, 1.5 = 150%)
  firstLineIndent              (unset)    First-line indent for body paragraphs (pt number or "0.5in", "1.25cm")

MARGINS                        DEFAULT    DESCRIPTION
  margin                       (unset)    CSS shorthand: 1=all, 2=t/b+l/r, 3=t+l/r+b, 4=t r b l. Units: pt (number), "cm", "mm", "in"/"inch"
  marginTop                    (unset)    Top margin; overrides shorthand
  marginRight                  (unset)    Right margin; overrides shorthand
  marginBottom                 (unset)    Bottom margin; overrides shorthand
  marginLeft                   (unset)    Left margin; overrides shorthand
  collapseEmptyLines           false      Omit blank-line separator paragraphs

FONTS                          DEFAULT    DESCRIPTION
  bodyFont                     (unset)    Body/paragraph font (e.g., "Times New Roman")
  headingFont                  (unset)    Font for all heading levels (e.g., "Arial")
  codeFont                     (unset)    Font for code blocks, inline code, HTML, tags (falls back to "Courier New")
  blockquoteFont               (unset)    Font for blockquotes (e.g., "Georgia")
  csFont                       (unset)    Complex-script font slot (Arabic, Hebrew, Devanagari)
  eastAsiaFont                 (unset)    East-Asian font slot (CJK)

BOOLEANS                       DEFAULT    DESCRIPTION
  linkUnderline                true       Whether hyperlinks are underlined
  heading1PageBreakBefore      false      Start every Heading 1 on a new page

ALIGNMENT                      DEFAULT    DESCRIPTION
  bodyAlign                    (unset)    Body paragraph alignment ("left", "center", "right", or "justify")
  imageHorizontalAlign         left       Image horizontal alignment ("left", "center", or "right")

IMAGE SIZING                   DEFAULT    DESCRIPTION
  imageDefaultSize             actual     "actual" (native), "auto" (scale down to fit page), "fit" (fill page)

See examples/sample-config.json for a ready-to-use config file.
`.trim();

export const CONFIG_HELP = `
PaperMD config file reference (JSON or YAML)
────────────────────────────────────────────

Use -c <file.json|file.yaml> to load a configuration file (or place .papermd.json,
.papermd.yaml, or .papermd.yml in the current directory for automatic discovery).
All fields are optional — omit any to use its default.

FIELD                          TYPE       DEFAULT     DESCRIPTION
  preset                       string     "default"   Built-in theme preset ("default", "academic", "report", "minimal")
  ignoreImage                  boolean    false       Skip all image processing
  ignoreFootnote               boolean    false       Skip footnote parsing
  ignoreHtml                   boolean    false       Skip inline/block HTML parsing
  htmlMode                     string     "safe"      "safe" (safe subset), "literal" (raw text), or "ignore"
  gfm                          boolean    true        GitHub Flavored Markdown
  math.engine                  string     "katex"     "katex" (native Word OMML) or "builtin" (Unicode)
  math.libreOfficeCompat       boolean    false       Use LibreOffice-compatible OMML constructs
  math.katexOptions            object     {}          Options passed directly to KaTeX
  diagrams                     boolean    true        Render fenced diagrams (Graphviz DOT, SVG; Mermaid in browser)
  codeHighlight                boolean    true        Syntax highlight fenced code blocks (or { enabled, lineNumbers, wrapLines })
  toc                          boolean    false       Insert native Word Table of Contents field (or { title, maxDepth, updateOnOpen })
  page.size                    string     "A4"        "A4", "Letter", "Legal", "A5", or "Custom"
  page.orientation             string     "portrait"  "portrait" or "landscape"
  page.coverPage               boolean    false       Render frontmatter title/subtitle/author/date on a standalone cover page
  page.differentFirstPage      boolean    false       Use distinct first-page header/footer
  page.header                  object     (unset)     { left, center, right, firstPage, showPageNumbers }
  page.footer                  object     (unset)     { left, center, right, firstPage, pageNumbers: true|"x-of-y"|"x" }
  footnoteMode                 string     "footnotes" "footnotes" (native Word footnotes) or "endnotes"
  numberFiguresAndTables       boolean    false       Auto-number figures and tables with captions
  emojiShortcodes              boolean    false       Replace :rocket:, :check:, etc.
  smartTypography              boolean    false       Curly quotes, em/en dashes, ellipsis
  landscapeWideTables          boolean    false       Place wide tables (>=6 cols) in landscape sections
  deterministic                boolean    false       Fixed ZIP & metadata timestamps for byte-identical output
  strict                       boolean    false       Exit non-zero (code 2) on any warning
  lang                         string     (auto)      Document BCP-47 language tag (e.g. "en-US", "ar-SA", "zh-CN")
  dir                          string     "auto"      Text direction: "ltr", "rtl", or "auto"
  theme                        object     {}          Theme overrides (run: papermd help theme)

See examples/sample-config.json and schemas/papermd-config.schema.json for the full schema.
`.trim();
