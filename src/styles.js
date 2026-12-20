/**
 * Shared Word document look-and-feel.
 * Keeps branding consistent so generators only fill content sections.
 */
const {
  AlignmentType,
  BorderStyle,
  HeadingLevel,
  LevelFormat,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
  ShadingType,
  Header,
  Footer,
  PageNumber,
} = require('docx');

const COLORS = {
  primary: '1F4E79',
  accent: '2E75B6',
  text: '2D2D2D',
  muted: '666666',
  border: 'D0D7DE',
  headerBg: '1F4E79',
  headerText: 'FFFFFF',
  altRow: 'F5F8FA',
};

const PAGE = {
  width: 11906,
  height: 16838,
  margin: 720,
  // Top margin stays closer to the original layout now that the title header is hidden.
  marginTop: 720,
  // Extra bottom room so the page-number footer does not collide with body text.
  marginBottom: 1008,
  header: 504,
  footer: 504,
};

// Usable content width so tables stretch edge-to-edge within page margins
const CONTENT_WIDTH = PAGE.width - PAGE.margin * 2;

const BULLET_NUMBERING_REF = 'doc-bullet';
const NUMBER_NUMBERING_REF = 'doc-number';
const SHORT_LIST_KEEP_LIMIT = 8;

/**
 * Shared numbering definitions for Word lists.
 * Manual "•" / "1." characters are avoided so lists indent and restart correctly.
 */
const DOCUMENT_NUMBERING = {
  config: [
    {
      reference: BULLET_NUMBERING_REF,
      levels: [
        {
          level: 0,
          format: LevelFormat.BULLET,
          text: '•',
          alignment: AlignmentType.LEFT,
          style: {
            paragraph: {
              indent: { left: 420, hanging: 240 },
            },
            run: {
              font: 'Calibri',
              size: 24,
            },
          },
        },
      ],
    },
    {
      reference: NUMBER_NUMBERING_REF,
      levels: [
        {
          level: 0,
          format: LevelFormat.DECIMAL,
          text: '%1.',
          alignment: AlignmentType.LEFT,
          style: {
            paragraph: {
              indent: { left: 420, hanging: 240 },
            },
            run: {
              font: 'Calibri',
              size: 24,
            },
          },
        },
      ],
    },
  ],
};

function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    // Keep the section title with the first paragraph or table that follows.
    keepNext: true,
    keepLines: true,
    spacing: { before: 360, after: 160 },
    children: [
      new TextRun({
        text,
        bold: true,
        color: COLORS.primary,
        font: 'Calibri',
        size: 30, // 15pt — slight bump over original 14pt
      }),
    ],
  });
}

function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    keepNext: true,
    keepLines: true,
    spacing: { before: 240, after: 100 },
    children: [
      new TextRun({
        text,
        bold: true,
        color: COLORS.accent,
        font: 'Calibri',
        size: 26, // 13pt
      }),
    ],
  });
}

function bodyText(text) {
  return new Paragraph({
    keepLines: true,
    spacing: { after: 120 },
    children: [
      new TextRun({
        text: text || '',
        color: COLORS.text,
        font: 'Calibri',
        size: 24, // 12pt body
      }),
    ],
  });
}

/**
 * Renders one Word bullet using numbering, not a typed "•" prefix.
 * keepNext is used by short lists so the group stays on one page when possible.
 */
function bullet(text, { keepNext = false, keepLines = true } = {}) {
  return new Paragraph({
    numbering: {
      reference: BULLET_NUMBERING_REF,
      level: 0,
    },
    keepNext,
    keepLines,
    spacing: { after: 60 },
    children: [
      new TextRun({
        text: text || '',
        color: COLORS.text,
        font: 'Calibri',
        size: 24,
      }),
    ],
  });
}

/**
 * Renders one numbered step. instance restarts each processing-flow list at 1.
 */
function numbered(text, { instance = 0, keepNext = false, keepLines = true } = {}) {
  return new Paragraph({
    numbering: {
      reference: NUMBER_NUMBERING_REF,
      level: 0,
      instance,
    },
    keepNext,
    keepLines,
    spacing: { after: 60 },
    children: [
      new TextRun({
        text: text || '',
        color: COLORS.text,
        font: 'Calibri',
        size: 24,
      }),
    ],
  });
}

function shouldKeepListTogether(itemCount) {
  return itemCount > 0 && itemCount <= SHORT_LIST_KEEP_LIMIT;
}

/**
 * Builds a bullet list and keeps short lists from splitting across pages.
 */
function bulletList(items) {
  const listItems = Array.isArray(items) ? items : [];
  const keepTogether = shouldKeepListTogether(listItems.length);
  return listItems.map((item, index) =>
    bullet(item, { keepNext: keepTogether && index < listItems.length - 1 })
  );
}

/**
 * Builds a numbered list for one flow. A unique instance prevents 1..n continuing into the next flow.
 */
function numberedList(items, instance = 0) {
  const listItems = Array.isArray(items) ? items : [];
  const keepTogether = shouldKeepListTogether(listItems.length);
  return listItems.map((item, index) =>
    numbered(item, {
      instance,
      keepNext: keepTogether && index < listItems.length - 1,
    })
  );
}

function mutedText(text) {
  return new Paragraph({
    spacing: { after: 80 },
    children: [
      new TextRun({
        text,
        italics: true,
        color: COLORS.muted,
        font: 'Calibri',
        size: 22, // 11pt
      }),
    ],
  });
}

/**
 * Document title only — no subtitle/module/author/version/generated metadata.
 * Keeps the first page focused on the feature name.
 */
function titleBlock({ title }) {
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      keepNext: true,
      spacing: { after: 160 },
      children: [
        new TextRun({
          text: title,
          bold: true,
          color: COLORS.primary,
          font: 'Calibri',
          size: 44, // 22pt
        }),
      ],
    }),
    new Paragraph({
      spacing: { after: 280 },
      border: {
        bottom: { style: BorderStyle.SINGLE, size: 12, color: COLORS.primary },
      },
      children: [],
    }),
  ];
}

function cellParagraph(text, { bold = false, color = COLORS.text } = {}) {
  return new Paragraph({
    wordWrap: true,
    spacing: { before: 40, after: 40 },
    children: [
      new TextRun({
        text: text == null ? '' : String(text),
        bold,
        color,
        font: 'Calibri',
        size: 20, // 10pt table text
      }),
    ],
  });
}

// Inner cell padding so text doesn't sit flush against borders
const CELL_MARGINS = {
  top: 80,
  bottom: 80,
  left: 120,
  right: 120,
};

const CELL_BORDERS = {
  top: { style: BorderStyle.SINGLE, size: 4, color: COLORS.border },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: COLORS.border },
  left: { style: BorderStyle.SINGLE, size: 4, color: COLORS.border },
  right: { style: BorderStyle.SINGLE, size: 4, color: COLORS.border },
};

/**
 * Resolves table column widths to the printable content width.
 * Ratios such as 0.2 are treated as shares; DXA values are scaled to fit.
 */
function resolveColumnWidths(colCount, columnWidths) {
  const fallback = Array(colCount).fill(Math.floor(CONTENT_WIDTH / colCount));
  fallback[colCount - 1] = CONTENT_WIDTH - fallback[0] * (colCount - 1);

  if (!Array.isArray(columnWidths) || columnWidths.length !== colCount) {
    return fallback;
  }

  const numericWidths = columnWidths.map((width) => Number(width) || 0);
  const widthTotal = numericWidths.reduce((sum, width) => sum + width, 0);
  if (widthTotal <= 0) return fallback;

  // Values at or below 1 are layout ratios, which keeps call sites readable.
  const sourceWidths =
    numericWidths.every((width) => width <= 1)
      ? numericWidths.map((width) => width * CONTENT_WIDTH)
      : numericWidths;

  const sourceTotal = sourceWidths.reduce((sum, width) => sum + width, 0);
  const scaled = sourceWidths.map((width) => Math.floor((width / sourceTotal) * CONTENT_WIDTH));
  scaled[colCount - 1] = CONTENT_WIDTH - scaled.slice(0, -1).reduce((sum, width) => sum + width, 0);
  return scaled;
}

/**
 * Builds a branded table. Optional columnWidths keep short labels narrow and purpose text wide.
 */
function createTable(headers, rows, { columnWidths } = {}) {
  const colCount = headers.length;
  const resolvedWidths = resolveColumnWidths(colCount, columnWidths);

  const headerRow = new TableRow({
    // Repeat the header when a long table continues onto the next page.
    tableHeader: true,
    cantSplit: true,
    children: headers.map(
      (header, columnIndex) =>
        new TableCell({
          width: { size: resolvedWidths[columnIndex], type: WidthType.DXA },
          margins: CELL_MARGINS,
          verticalAlign: VerticalAlign.CENTER,
          shading: { type: ShadingType.CLEAR, fill: COLORS.headerBg },
          borders: CELL_BORDERS,
          children: [cellParagraph(header, { bold: true, color: COLORS.headerText })],
        })
    ),
  });

  const dataRows = rows.map(
    (row, index) =>
      new TableRow({
        // Prevent a single row from breaking across pages and leaving orphaned cell text.
        cantSplit: true,
        children: row.map(
          (value, columnIndex) =>
            new TableCell({
              width: { size: resolvedWidths[columnIndex], type: WidthType.DXA },
              margins: CELL_MARGINS,
              verticalAlign: VerticalAlign.CENTER,
              shading:
                index % 2 === 1
                  ? { type: ShadingType.CLEAR, fill: COLORS.altRow }
                  : undefined,
              borders: CELL_BORDERS,
              children: [cellParagraph(value)],
            })
        ),
      })
  );

  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: resolvedWidths,
    layout: TableLayoutType.FIXED,
    rows: [headerRow, ...dataRows],
  });
}

function documentChrome({ title } = {}) {
  // title is accepted for backward compatibility; the repeating page header is hidden.
  void title;

  return {
    headers: {
      default: new Header({
        children: [new Paragraph({ children: [] })],
      }),
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [
              new TextRun({
                text: 'Page ',
                color: COLORS.muted,
                font: 'Calibri',
                size: 18,
              }),
              new TextRun({
                children: [PageNumber.CURRENT],
                color: COLORS.muted,
                font: 'Calibri',
                size: 18,
              }),
            ],
          }),
        ],
      }),
    },
  };
}

/**
 * Page setup used by every generated section so margins stay consistent with header/footer chrome.
 */
function pageProperties() {
  return {
    page: {
      size: {
        width: PAGE.width,
        height: PAGE.height,
      },
      margin: {
        top: PAGE.marginTop,
        right: PAGE.margin,
        bottom: PAGE.marginBottom,
        left: PAGE.margin,
        header: PAGE.header,
        footer: PAGE.footer,
      },
    },
  };
}

async function saveDocument(doc, outputPath) {
  const buffer = await Packer.toBuffer(doc);
  const fs = require('fs');
  const path = require('path');
  fs.mkdirSync(path.dirname(outputPath), { recursive: true });
  fs.writeFileSync(outputPath, buffer);
  return outputPath;
}

module.exports = {
  COLORS,
  PAGE,
  CONTENT_WIDTH,
  DOCUMENT_NUMBERING,
  AlignmentType,
  HeadingLevel,
  Packer,
  Paragraph,
  TextRun,
  heading1,
  heading2,
  bodyText,
  bullet,
  bulletList,
  numbered,
  numberedList,
  mutedText,
  titleBlock,
  createTable,
  documentChrome,
  pageProperties,
  saveDocument,
};
