import {
  BorderStyle,
  Document,
  HeightRule,
  HorizontalPositionRelativeFrom,
  ImageRun,
  LineRuleType,
  Paragraph,
  Packer,
  SectionType,
  Table,
  TableBorders,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlignTable,
  TextWrappingType,
  VerticalPositionRelativeFrom,
  WidthType,
} from "docx";
import type {
  ImageItem,
  PageData,
  TableBorder,
  TableItem,
  TextItem,
} from "./types";

const TWIPS_PER_POINT = 20;
const EMU_PER_POINT = 12700;
const PIXELS_PER_POINT = 96 / 72;

type TextLine = {
  y: number;
  height: number;
  items: TextItem[];
};

type PageBlock =
  | { type: "text"; y: number; height: number; line: TextLine }
  | { type: "table"; y: number; height: number; table: TableItem };

// Builds a Word document with one correctly sized section for each PDF page.
export async function buildDocx(pages: PageData[]): Promise<Buffer> {
  const sections = pages.map((page) => ({
    properties: {
      page: {
        size: {
          width: Math.round(page.width * TWIPS_PER_POINT),
          height: Math.round(page.height * TWIPS_PER_POINT),
        },
        margin: {
          top: 0,
          right: 0,
          bottom: 0,
          left: 0,
        },
      },
      type: SectionType.NEXT_PAGE,
    },
    children: [
      ...createPageBlocks(page),
      ...page.imageItems.map(createImageParagraph),
      ...(page.vectorImage
        ? [createVectorParagraph(page, page.vectorImage)]
        : []),
    ],
  }));
  const document = new Document({ sections });

  return Packer.toBuffer(document);
}

// Places text and tables in page order so Word and the browser preview agree.
function createPageBlocks(page: PageData) {
  const blocks: PageBlock[] = [
    ...getTextLines(page.textItems).map((line) => ({
      type: "text" as const,
      y: line.y,
      height: line.height,
      line,
    })),
    ...page.tables.map((table) => ({
      type: "table" as const,
      y: table.yPositions[0],
      height:
        table.yPositions[table.yPositions.length - 1] - table.yPositions[0],
      table,
    })),
  ].sort((left, right) => left.y - right.y);
  const children = [];
  let flowY = 0;

  for (const block of blocks) {
    const before = Math.max(0, block.y - flowY);
    if (block.type === "text") {
      children.push(createTextParagraph(block.line, before));
    } else {
      if (before > 0) {
        children.push(createSpacerParagraph(before));
      }
      children.push(createWordTable(block.table));
    }

    flowY = Math.max(flowY, block.y) + block.height;
  }

  return children;
}

// Groups text fragments that sit on the same line and sorts them by position.
function getTextLines(items: TextItem[]): TextLine[] {
  const lines: TextLine[] = [];

  for (const item of items) {
    let line = lines.find((candidate) => Math.abs(candidate.y - item.y) <= 2);

    if (!line) {
      line = { y: item.y, height: item.fontSize, items: [] };
      lines.push(line);
    }

    line.items.push(item);
    line.height = Math.max(line.height, item.fontSize);
    line.y =
      line.items.reduce((total, lineItem) => total + lineItem.y, 0) /
      line.items.length;
  }

  for (const line of lines) {
    line.items.sort((left, right) => left.x - right.x);
  }

  return lines.sort((left, right) => left.y - right.y);
}

// Creates a positioned paragraph for one line of PDF text.
function createTextParagraph(
  line: TextLine,
  before: number,
  originX = 0,
  allowLineGrowth = false,
) {
  const left = Math.min(...line.items.map((item) => item.x)) - originX;
  const runs = line.items.flatMap((item, index) => {
    const previous = line.items[index - 1];
    const gap = previous ? item.x - previous.x - previous.width : 0;
    const spaces = Math.min(
      20,
      Math.max(0, Math.round(gap / Math.max(1, item.fontSize * 0.25))),
    );
    const textRuns = [];

    if (spaces > 0) {
      textRuns.push(new TextRun(" ".repeat(spaces)));
    }

    textRuns.push(
      new TextRun({
        text: item.text,
        font: getWordFont(item.fontName),
        size: Math.max(1, Math.round(item.fontSize * 2)),
        bold: item.bold,
        italics: item.italic,
      }),
    );

    return textRuns;
  });

  return new Paragraph({
    children: runs,
    indent: {
      left: Math.round(left * TWIPS_PER_POINT),
    },
    spacing: {
      before: Math.round(before * TWIPS_PER_POINT),
      after: 0,
      line: Math.round(line.height * TWIPS_PER_POINT),
      lineRule: allowLineGrowth
        ? LineRuleType.AT_LEAST
        : LineRuleType.EXACT,
    },
  });
}

// Adds only the vertical gap needed to place the next table on the page.
function createSpacerParagraph(height: number) {
  return new Paragraph({
    spacing: {
      before: Math.round(height * TWIPS_PER_POINT),
      after: 0,
      line: 1,
      lineRule: LineRuleType.EXACT,
    },
  });
}

// Creates an editable Word table from a ruled PDF table.
function createWordTable(table: TableItem) {
  const columnWidths = table.xPositions
    .slice(1)
    .map(
      (position, index) =>
        Math.round((position - table.xPositions[index]) * TWIPS_PER_POINT),
    );
  const rowHeights = table.yPositions
    .slice(1)
    .map(
      (position, index) =>
        Math.round((position - table.yPositions[index]) * TWIPS_PER_POINT),
    );
  const rows = table.cells.map(
    (cells, row) =>
      new TableRow({
        cantSplit: true,
        height: {
          value: Math.max(1, rowHeights[row]),
          rule: HeightRule.ATLEAST,
        },
        children: cells.map(
          (items, column) =>
            new TableCell({
              children: createCellParagraphs(
                items,
                table.xPositions[column],
                table.yPositions[row],
              ),
              width: {
                size: columnWidths[column],
                type: WidthType.DXA,
              },
              margins: { top: 0, right: 0, bottom: 0, left: 0 },
              verticalAlign: VerticalAlignTable.TOP,
              borders: {
                top: toWordBorder(table.horizontalBorders[row][column]),
                bottom: toWordBorder(
                  table.horizontalBorders[row + 1][column],
                ),
                left: toWordBorder(table.verticalBorders[row][column]),
                right: toWordBorder(
                  table.verticalBorders[row][column + 1],
                ),
              },
            }),
        ),
      }),
  );
  const width = columnWidths.reduce((total, column) => total + column, 0);

  return new Table({
    rows,
    width: { size: width, type: WidthType.DXA },
    columnWidths,
    layout: TableLayoutType.FIXED,
    indent: {
      size: Math.round(table.xPositions[0] * TWIPS_PER_POINT),
      type: WidthType.DXA,
    },
    margins: { top: 0, right: 0, bottom: 0, left: 0 },
    borders: TableBorders.NONE,
  });
}

// Keeps each cell's text editable and positioned within its original cell.
function createCellParagraphs(
  items: TextItem[],
  left: number,
  top: number,
) {
  if (items.length === 0) {
    return [
      new Paragraph({
        spacing: { before: 0, after: 0 },
      }),
    ];
  }

  const lines = getTextLines(items);
  let flowY = top;

  return lines.map((line) => {
    const before = Math.max(0, line.y - flowY);
    flowY = Math.max(flowY, line.y) + line.height;
    return createTextParagraph(line, before, left, true);
  });
}

// Converts a PDF border color and width to a Word table-cell border.
function toWordBorder(border: TableBorder | null) {
  if (!border) {
    return { style: BorderStyle.NIL };
  }

  return {
    style: BorderStyle.SINGLE,
    color: border.color.replace(/^#/, ""),
    size: Math.max(1, Math.round(border.width * 8)),
  };
}

// Adds a transparent page image behind the editable text to preserve PDF lines.
function createVectorParagraph(page: PageData, image: Uint8Array) {
  return new Paragraph({
    children: [
      new ImageRun({
        type: "png",
        data: image,
        transformation: {
          width: page.width * PIXELS_PER_POINT,
          height: page.height * PIXELS_PER_POINT,
        },
        floating: {
          horizontalPosition: {
            relative: HorizontalPositionRelativeFrom.PAGE,
            offset: 0,
          },
          verticalPosition: {
            relative: VerticalPositionRelativeFrom.PAGE,
            offset: 0,
          },
          wrap: { type: TextWrappingType.NONE },
          behindDocument: true,
          allowOverlap: true,
        },
      }),
    ],
    spacing: {
      before: 0,
      after: 0,
      line: 1,
      lineRule: LineRuleType.EXACT,
    },
  });
}

// Creates a page-anchored image at its original PDF position and size.
function createImageParagraph(image: ImageItem) {
  return new Paragraph({
    children: [
      new ImageRun({
        type: "png",
        data: image.data,
        transformation: {
          width: image.width * PIXELS_PER_POINT,
          height: image.height * PIXELS_PER_POINT,
        },
        floating: {
          horizontalPosition: {
            relative: HorizontalPositionRelativeFrom.PAGE,
            offset: Math.round(image.x * EMU_PER_POINT),
          },
          verticalPosition: {
            relative: VerticalPositionRelativeFrom.PAGE,
            offset: Math.round(image.y * EMU_PER_POINT),
          },
          wrap: { type: TextWrappingType.NONE },
          allowOverlap: true,
        },
      }),
    ],
    spacing: { before: 0, after: 0 },
  });
}

// Chooses a basic Word font based on the PDF font family name.
function getWordFont(fontName: string) {
  const name = fontName.toLowerCase();
  const isSerif = name.includes("serif") && !name.includes("sans-serif");

  return name.includes("times") || isSerif ? "Times New Roman" : "Arial";
}
