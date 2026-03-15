/**
 * Arabic DOCX Generator Module
 * Creates professional RTL Arabic Word documents with:
 * - Entity highlighting (names, numbers, dates) in RED
 * - Two logos in the header
 * - Professional tables
 * - SVG diagram embedding
 */

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  ImageRun, Header, Footer, AlignmentType, HeadingLevel,
  BorderStyle, WidthType, ShadingType, PageNumber, PageBreak,
  LevelFormat, VerticalAlign
} = require("docx");

// ─── Configuration ───────────────────────────────────────────────
const COLORS = {
  RED: "FF0000",
  BLACK: "000000",
  WHITE: "FFFFFF",
  HEADER_BG: "1B3A4B",
  TABLE_HEADER_BG: "1B3A4B",
  TABLE_HEADER_TEXT: "FFFFFF",
  TABLE_ALT_ROW: "F2F7FA",
  TABLE_BORDER: "B0BEC5",
  GREEN_ACCENT: "4CAF50",
  GRAY: "666666",
  LIGHT_GRAY: "999999",
};

const FONTS = {
  ARABIC: "Tahoma",
  ARABIC_ALT: "Arial",
};

const PAGE = {
  WIDTH: 11906,
  HEIGHT: 16838,
  MARGIN_TOP: 1800,
  MARGIN_BOTTOM: 1200,
  MARGIN_LEFT: 1200,
  MARGIN_RIGHT: 1200,
};

const CONTENT_WIDTH = PAGE.WIDTH - PAGE.MARGIN_LEFT - PAGE.MARGIN_RIGHT;

// ─── Text Parsing ────────────────────────────────────────────────

/**
 * Parse tagged content into TextRun array.
 * [NAME]text[/NAME] → RED bold
 * [NUMBER]text[/NUMBER] → RED bold
 * [DATE]text[/DATE] → RED bold
 */
function parseTaggedText(text, baseFontSize = 18, baseBold = false) {
  const runs = [];
  const tagRegex = /\[(NAME|NUMBER|DATE)\](.*?)\[\/\1\]/gs;
  let lastIndex = 0;
  let match;

  while ((match = tagRegex.exec(text)) !== null) {
    if (match.index > lastIndex) {
      const before = text.substring(lastIndex, match.index);
      if (before) {
        runs.push(new TextRun({
          text: before,
          font: FONTS.ARABIC,
          size: baseFontSize,
          bold: baseBold,
          color: COLORS.BLACK,
          rightToLeft: true,
        }));
      }
    }

    runs.push(new TextRun({
      text: match[2],
      font: FONTS.ARABIC,
      size: baseFontSize,
      bold: true,
      color: COLORS.RED,
      rightToLeft: true,
    }));

    lastIndex = match.index + match[0].length;
  }

  if (lastIndex < text.length) {
    const remaining = text.substring(lastIndex);
    if (remaining) {
      runs.push(new TextRun({
        text: remaining,
        font: FONTS.ARABIC,
        size: baseFontSize,
        bold: baseBold,
        color: COLORS.BLACK,
        rightToLeft: true,
      }));
    }
  }

  if (runs.length === 0) {
    runs.push(new TextRun({
      text: text,
      font: FONTS.ARABIC,
      size: baseFontSize,
      bold: baseBold,
      color: COLORS.BLACK,
      rightToLeft: true,
    }));
  }

  return runs;
}

// ─── Table Builder ───────────────────────────────────────────────

function parseTableBlock(tableText) {
  const lines = tableText.trim().split("\n").filter((l) => l.trim());
  const rows = [];
  for (const line of lines) {
    if (line.match(/^\|[\s\-|]+\|$/)) continue;
    const cells = line.split("|").map((c) => c.trim()).filter((c) => c.length > 0);
    if (cells.length > 0) rows.push(cells);
  }
  return rows;
}

function createTable(tableData) {
  if (!tableData || tableData.length === 0) return null;

  const numCols = Math.max(...tableData.map((r) => r.length));
  const colWidth = Math.floor(CONTENT_WIDTH / numCols);
  const columnWidths = Array(numCols).fill(colWidth);
  columnWidths[numCols - 1] = CONTENT_WIDTH - colWidth * (numCols - 1);

  const border = { style: BorderStyle.SINGLE, size: 1, color: COLORS.TABLE_BORDER };
  const borders = { top: border, bottom: border, left: border, right: border };

  const rows = tableData.map((rowData, rowIndex) => {
    const isHeader = rowIndex === 0;
    const isAltRow = rowIndex % 2 === 0 && rowIndex > 0;

    const cells = [];
    for (let ci = 0; ci < numCols; ci++) {
      const cellText = ci < rowData.length ? rowData[ci] : "";

      // For header row, use white text (no red tagging)
      const cellRuns = isHeader
        ? [new TextRun({
            text: cellText,
            font: FONTS.ARABIC,
            size: 16,
            bold: true,
            color: COLORS.TABLE_HEADER_TEXT,
            rightToLeft: true,
          })]
        : parseTaggedText(cellText, 15, false);

      cells.push(new TableCell({
        borders,
        width: { size: columnWidths[ci], type: WidthType.DXA },
        shading: {
          fill: isHeader ? COLORS.TABLE_HEADER_BG : isAltRow ? COLORS.TABLE_ALT_ROW : COLORS.WHITE,
          type: ShadingType.CLEAR,
        },
        verticalAlign: VerticalAlign.CENTER,
        margins: { top: 60, bottom: 60, left: 80, right: 80 },
        children: [
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            bidirectional: true,
            children: cellRuns,
          }),
        ],
      }));
    }

    return new TableRow({ children: cells, tableHeader: isHeader });
  });

  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths,
    rows,
  });
}

// ─── Header & Footer ────────────────────────────────────────────

function buildHeader(logoLeftBuf, logoRightBuf, title) {
  const children = [];
  const headerRuns = [];

  // Right logo (appears first in RTL)
  if (logoRightBuf) {
    try {
      headerRuns.push(new ImageRun({
        type: "png",
        data: logoRightBuf,
        transformation: { width: 120, height: 80 },
        altText: { title: "Logo Right", description: "Organization Logo", name: "logo_right" },
      }));
    } catch (e) {
      console.warn("Could not add right logo:", e.message);
    }
  }

  headerRuns.push(new TextRun({ text: "\t", font: FONTS.ARABIC }));

  // Center title
  if (title) {
    headerRuns.push(new TextRun({
      text: title,
      font: FONTS.ARABIC,
      size: 16,
      color: COLORS.HEADER_BG,
      rightToLeft: true,
    }));
  }

  headerRuns.push(new TextRun({ text: "\t", font: FONTS.ARABIC }));

  // Left logo
  if (logoLeftBuf) {
    try {
      headerRuns.push(new ImageRun({
        type: "png",
        data: logoLeftBuf,
        transformation: { width: 120, height: 80 },
        altText: { title: "Logo Left", description: "Ministry Logo", name: "logo_left" },
      }));
    } catch (e) {
      console.warn("Could not add left logo:", e.message);
    }
  }

  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    bidirectional: true,
    tabStops: [
      { type: "center", position: Math.floor(CONTENT_WIDTH / 2) },
      { type: "right", position: CONTENT_WIDTH },
    ],
    children: headerRuns,
  }));

  // Green separator line
  children.push(new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: COLORS.GREEN_ACCENT, space: 1 } },
    spacing: { after: 200 },
    children: [],
  }));

  return new Header({ children });
}

function buildFooter() {
  return new Footer({
    children: [
      new Paragraph({
        border: { top: { style: BorderStyle.SINGLE, size: 4, color: COLORS.TABLE_BORDER, space: 1 } },
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({ text: "صفحة ", font: FONTS.ARABIC, size: 16, color: COLORS.GRAY, rightToLeft: true }),
          new TextRun({ children: [PageNumber.CURRENT], font: FONTS.ARABIC, size: 16, color: COLORS.GRAY }),
        ],
      }),
    ],
  });
}

// ─── Content Parser ──────────────────────────────────────────────

function parseStructuredContent(content) {
  const elements = [];
  const lines = content.split("\n");
  let i = 0;
  let inTable = false;
  let tableBuffer = [];

  while (i < lines.length) {
    const line = lines[i].trim();

    if (!line) { i++; continue; }

    // Table markers
    if (line === "[TABLE_START]") {
      inTable = true;
      tableBuffer = [];
      i++;
      continue;
    }

    if (line === "[TABLE_END]") {
      inTable = false;
      if (tableBuffer.length > 0) {
        const tableData = parseTableBlock(tableBuffer.join("\n"));
        const table = createTable(tableData);
        if (table) {
          elements.push(table);
          elements.push(new Paragraph({ spacing: { after: 200 }, children: [] }));
        }
      }
      i++;
      continue;
    }

    if (inTable) { tableBuffer.push(line); i++; continue; }

    // Diagram placeholder
    if (line === "[DIAGRAM_START]") {
      while (i < lines.length && lines[i].trim() !== "[DIAGRAM_END]") i++;
      i++;
      elements.push(new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 200, after: 200 },
        children: [new TextRun({
          text: "[ رسم بياني ]",
          font: FONTS.ARABIC,
          size: 20,
          italics: true,
          color: COLORS.LIGHT_GRAY,
          rightToLeft: true,
        })],
      }));
      continue;
    }

    // Headings
    if (line.startsWith("### ")) {
      elements.push(new Paragraph({
        heading: HeadingLevel.HEADING_3,
        alignment: AlignmentType.RIGHT,
        bidirectional: true,
        spacing: { before: 200, after: 120 },
        children: [new TextRun({
          text: line.substring(4).trim(),
          font: FONTS.ARABIC, size: 24, bold: true, color: COLORS.HEADER_BG, rightToLeft: true,
        })],
      }));
      i++; continue;
    }

    if (line.startsWith("## ") && !line.startsWith("### ")) {
      elements.push(new Paragraph({
        heading: HeadingLevel.HEADING_2,
        alignment: AlignmentType.RIGHT,
        bidirectional: true,
        spacing: { before: 280, after: 180 },
        children: [new TextRun({
          text: line.substring(3).trim(),
          font: FONTS.ARABIC, size: 28, bold: true, color: COLORS.HEADER_BG, rightToLeft: true,
        })],
      }));
      i++; continue;
    }

    if (line.startsWith("# ") && !line.startsWith("## ")) {
      elements.push(new Paragraph({
        heading: HeadingLevel.HEADING_1,
        alignment: AlignmentType.RIGHT,
        bidirectional: true,
        spacing: { before: 360, after: 240 },
        children: [new TextRun({
          text: line.substring(2).trim(),
          font: FONTS.ARABIC, size: 32, bold: true, color: COLORS.HEADER_BG, rightToLeft: true,
        })],
      }));
      i++; continue;
    }

    // Regular paragraph
    elements.push(new Paragraph({
      alignment: AlignmentType.RIGHT,
      bidirectional: true,
      spacing: { after: 120, line: 360 },
      children: parseTaggedText(line, 20, false),
    }));
    i++;
  }

  return elements;
}

// ─── SVG Diagram Handling ────────────────────────────────────────

async function insertDiagrams(elements, svgContent) {
  if (!svgContent) return;

  const svgRegex = /\[SVG_START_(\d+)\]([\s\S]*?)\[SVG_END_\1\]/g;
  let match;
  let diagramIndex = 0;

  while ((match = svgRegex.exec(svgContent)) !== null) {
    try {
      const sharp = require("sharp");
      const svgBuffer = Buffer.from(match[2].trim());
      const pngBuffer = await sharp(svgBuffer).png().resize(600, 400, { fit: "inside" }).toBuffer();

      // Find the next diagram placeholder and replace it
      for (let ei = 0; ei < elements.length; ei++) {
        if (elements[ei] instanceof Paragraph) {
          const str = JSON.stringify(elements[ei]);
          if (str.includes("رسم بياني")) {
            elements[ei] = new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 200, after: 200 },
              children: [new ImageRun({
                type: "png",
                data: pngBuffer,
                transformation: { width: 480, height: 320 },
                altText: {
                  title: `Diagram ${match[1]}`,
                  description: `Diagram ${match[1]}`,
                  name: `diagram_${match[1]}`,
                },
              })],
            });
            break;
          }
        }
      }

      diagramIndex++;
    } catch (e) {
      console.warn(`Could not convert diagram ${match[1]}:`, e.message);
    }
  }
}

// ─── Main Export ─────────────────────────────────────────────────

async function generateDocx({ structuredContent, diagramsSvg, fileName, headerTitle, logoLeft, logoRight }) {
  // Parse content
  const contentElements = parseStructuredContent(structuredContent);

  // Insert diagram images
  await insertDiagrams(contentElements, diagramsSvg);

  // Detect title from content if not provided
  const autoTitle = headerTitle || (() => {
    const firstHeading = structuredContent.match(/^#\s+(.+)$/m);
    return firstHeading ? firstHeading[1].trim() : fileName;
  })();

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: FONTS.ARABIC, size: 20, rightToLeft: true },
        },
      },
      paragraphStyles: [
        {
          id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { size: 32, bold: true, font: FONTS.ARABIC, color: COLORS.HEADER_BG },
          paragraph: { spacing: { before: 360, after: 240 }, outlineLevel: 0 },
        },
        {
          id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { size: 28, bold: true, font: FONTS.ARABIC, color: COLORS.HEADER_BG },
          paragraph: { spacing: { before: 280, after: 180 }, outlineLevel: 1 },
        },
        {
          id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { size: 24, bold: true, font: FONTS.ARABIC, color: COLORS.HEADER_BG },
          paragraph: { spacing: { before: 200, after: 120 }, outlineLevel: 2 },
        },
      ],
    },
    sections: [{
      properties: {
        page: {
          size: { width: PAGE.WIDTH, height: PAGE.HEIGHT },
          margin: {
            top: PAGE.MARGIN_TOP, bottom: PAGE.MARGIN_BOTTOM,
            left: PAGE.MARGIN_LEFT, right: PAGE.MARGIN_RIGHT,
          },
        },
        bidi: true,
      },
      headers: { default: buildHeader(logoLeft, logoRight, autoTitle) },
      footers: { default: buildFooter() },
      children: contentElements,
    }],
  });

  return Packer.toBuffer(doc);
}

module.exports = { generateDocx };
