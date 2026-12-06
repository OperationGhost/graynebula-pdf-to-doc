import sharp from "sharp";
import { getDocument, OPS } from "pdfjs-dist/legacy/build/pdf.mjs";
import type { PDFPageProxy } from "pdfjs-dist";
import type { ImageItem, PageData, TableBorder, TableItem, TextItem } from "./types";

type Matrix = [number, number, number, number, number, number];

type PdfTextItem = {
  str: string;
  transform: number[];
  fontName: string;
  width: number;
};

type PdfImage = {
  data?: Uint8Array;
  width?: number;
  height?: number;
};

type GraphicsState = {
  transform: Matrix;
  strokeColor: string;
  fillColor: string;
  lineWidth: number;
  lineCap: number;
  lineJoin: number;
  dashArray: number[];
  dashPhase: number;
};

type PageGraphics = {
  imageItems: ImageItem[];
  vectorPaths: VectorPath[];
};

type LineSegment = {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  color: string;
  width: number;
  segmentId: string;
};

type VectorPath = {
  svg: string;
  lineSegments: LineSegment[];
};

type AxisLine = LineSegment & {
  orientation: "horizontal" | "vertical";
  position: number;
  start: number;
  end: number;
};

// Reads each page's text and image content from a digital PDF.
export async function extractPdf(data: Uint8Array): Promise<PageData[]> {
  // PDF.js automatically uses its workerless path when it detects Node.js.
  const loadingTask = getDocument({ data, useSystemFonts: true });

  try {
    const pdf = await loadingTask.promise;
    const pages: PageData[] = [];

    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
      const page = await pdf.getPage(pageNumber);
      const viewport = page.getViewport({ scale: 1 });
      const textContent = await page.getTextContent();
      const textItems = getTextItems(
        textContent.items,
        textContent.styles,
        page,
        viewport,
      );
      const graphics = await getPageGraphics(page, viewport);
      const pageContent = await createPageContent(
        graphics.vectorPaths,
        textItems,
        viewport,
      );

      pages.push({
        width: viewport.width,
        height: viewport.height,
        textItems: pageContent.textItems,
        imageItems: graphics.imageItems,
        tables: pageContent.tables,
        vectorImage: pageContent.vectorImage,
      });
    }

    return pages;
  } finally {
    await loadingTask.destroy();
  }
}

// Converts PDF.js text positions to points measured from the page's top edge.
function getTextItems(
  pdfItems: Array<PdfTextItem | { type: string }>,
  styles: Record<string, { fontFamily: string; ascent?: number }>,
  page: PDFPageProxy,
  viewport: { transform: number[] },
): TextItem[] {
  return pdfItems.flatMap((item) => {
    if (!("str" in item) || !item.str.trim()) {
      return [];
    }

    const transform = multiplyMatrices(
      viewport.transform as Matrix,
      item.transform as Matrix,
    );
    const fontSize = Math.hypot(transform[2], transform[3]);
    const style = styles[item.fontName];
    const fontName = style?.fontFamily || item.fontName;
    const pdfFont = page.commonObjs.has(item.fontName)
      ? (page.commonObjs.get(item.fontName) as {
          bold?: boolean;
          italic?: boolean;
        })
      : undefined;

    return [
      {
        text: item.str,
        x: transform[4],
        y: transform[5] - fontSize * (style?.ascent ?? 1),
        width: item.width,
        fontSize,
        fontName,
        bold: pdfFont?.bold ?? /bold|black|heavy/i.test(item.fontName),
        italic: pdfFont?.italic ?? /italic|oblique/i.test(item.fontName),
      },
    ];
  });
}

// Extracts painted images and vector paths from the page operator list.
async function getPageGraphics(
  page: PDFPageProxy,
  viewport: { transform: number[]; width: number; height: number },
): Promise<PageGraphics> {
  const operatorList = await page.getOperatorList();
  const imageItems: ImageItem[] = [];
  const vectorPaths: VectorPath[] = [];
  const stateStack: GraphicsState[] = [];
  let state: GraphicsState = {
    transform: [1, 0, 0, 1, 0, 0],
    strokeColor: "#000000",
    fillColor: "#000000",
    lineWidth: 1,
    lineCap: 0,
    lineJoin: 0,
    dashArray: [],
    dashPhase: 0,
  };

  for (let index = 0; index < operatorList.fnArray.length; index += 1) {
    const operator = operatorList.fnArray[index];
    const args = operatorList.argsArray[index];

    if (operator === OPS.save) {
      stateStack.push({ ...state, transform: [...state.transform] as Matrix });
    } else if (operator === OPS.restore) {
      state = stateStack.pop() ?? state;
    } else if (operator === OPS.transform) {
      state = {
        ...state,
        transform: multiplyMatrices(state.transform, args as Matrix),
      };
    } else if (operator === OPS.setStrokeRGBColor) {
      state = { ...state, strokeColor: String(args[0]) };
    } else if (operator === OPS.setFillRGBColor) {
      state = { ...state, fillColor: String(args[0]) };
    } else if (operator === OPS.setStrokeTransparent) {
      state = { ...state, strokeColor: "none" };
    } else if (operator === OPS.setFillTransparent) {
      state = { ...state, fillColor: "none" };
    } else if (operator === OPS.setLineWidth) {
      state = { ...state, lineWidth: Number(args[0]) };
    } else if (operator === OPS.setLineCap) {
      state = { ...state, lineCap: Number(args[0]) };
    } else if (operator === OPS.setLineJoin) {
      state = { ...state, lineJoin: Number(args[0]) };
    } else if (operator === OPS.setDash) {
      state = {
        ...state,
        dashArray: Array.from(args[0] as number[]),
        dashPhase: Number(args[1]),
      };
    } else if (operator === OPS.constructPath) {
      const [paintOperator, pathData] = args as [
        number,
        ArrayLike<number> | ArrayLike<ArrayLike<number>> | null,
        Float32Array | null,
      ];
      if (pathData && pathData.length > 0 && pathData[0] !== null) {
        const pageTransform = multiplyMatrices(
          viewport.transform as Matrix,
          state.transform,
        );
        const path = createSvgPath(getPathCommands(pathData), pageTransform);
        const pathStyle = createSvgPathStyle(
          paintOperator,
          state,
          pageTransform,
        );

        if (path && pathStyle) {
          const pathId = vectorPaths.length;
          const scale = getTransformScale(pageTransform);
          const lineSegments =
            hasStrokeOperator(paintOperator) &&
            !hasFillOperator(paintOperator) &&
            state.strokeColor !== "none"
              ? getPathLineSegments(
                  getPathCommands(pathData),
                  pageTransform,
                )
              : null;

          vectorPaths.push({
            svg: `<path d="${path}" ${pathStyle}/>`,
            lineSegments:
              lineSegments?.map((segment) => ({
                ...segment,
                color: state.strokeColor,
                width: state.lineWidth * scale,
                segmentId: `${pathId}:${segment.x1}:${segment.y1}:${segment.x2}:${segment.y2}`,
              })) ?? [],
          });
        }
      }
    } else if (operator === OPS.paintImageXObject) {
      const image = await readImageObject(page, String(args[0]));
      await addImage(imageItems, image, state.transform, viewport);
    } else if (operator === OPS.paintInlineImageXObject) {
      await addImage(imageItems, args[0] as PdfImage, state.transform, viewport);
    } else if (operator === OPS.paintImageXObjectRepeat) {
      const image = await readImageObject(page, String(args[0]));
      const positions = args[3] as number[];

      for (let position = 0; position < positions.length; position += 2) {
        const repeatedTransform = multiplyMatrices(state.transform, [
          args[1],
          0,
          0,
          args[2],
          positions[position],
          positions[position + 1],
        ]);
        await addImage(imageItems, image, repeatedTransform, viewport);
      }
    } else if (operator === OPS.paintInlineImageXObjectGroup) {
      const image = args[0] as PdfImage;
      const imageTransforms = args[1] as { transform: Matrix }[];

      for (const imageTransform of imageTransforms) {
        const groupTransform = multiplyMatrices(
          state.transform,
          imageTransform.transform,
        );
        await addImage(imageItems, image, groupTransform, viewport);
      }
    }
  }

  return {
    imageItems,
    vectorPaths,
  };
}

// Converts detected ruled grids to Word table data and rasterizes other drawings.
async function createPageContent(
  vectorPaths: VectorPath[],
  textItems: TextItem[],
  viewport: { width: number; height: number },
) {
  const segments = vectorPaths.flatMap((path) => path.lineSegments);
  const candidates = getTableCandidates(segments, textItems);
  const tableSegments = new Set(
    candidates.flatMap((candidate) =>
      candidate.segments.map((segment) => segment.segmentId),
    ),
  );
  const tables = candidates.map((candidate) => candidate.table);
  const usedText = new Set(tables.flatMap((table) => table.cells.flat(2)));
  const remainingPaths = vectorPaths
    .filter(
      (path) =>
        path.lineSegments.length === 0 ||
        !path.lineSegments.every((segment) =>
          tableSegments.has(segment.segmentId),
        ),
    )
    .map((path) => path.svg);

  return {
    tables,
    textItems: textItems.filter((item) => !usedText.has(item)),
    vectorImage: await createVectorImage(remainingPaths, viewport),
  };
}

// Finds rectangular grid tables made from continuous horizontal and vertical lines.
function getTableCandidates(
  segments: LineSegment[],
  textItems: TextItem[],
): { table: TableItem; segments: LineSegment[] }[] {
  const axisLines = segments.flatMap((segment) => {
    const horizontal = Math.abs(segment.y1 - segment.y2) <= 1;
    const vertical = Math.abs(segment.x1 - segment.x2) <= 1;

    if (horizontal === vertical) {
      return [];
    }

    return [
      {
        ...segment,
        orientation: horizontal ? "horizontal" as const : "vertical" as const,
        position: horizontal
          ? (segment.y1 + segment.y2) / 2
          : (segment.x1 + segment.x2) / 2,
        start: horizontal
          ? Math.min(segment.x1, segment.x2)
          : Math.min(segment.y1, segment.y2),
        end: horizontal
          ? Math.max(segment.x1, segment.x2)
          : Math.max(segment.y1, segment.y2),
      },
    ];
  });
  const candidates: { table: TableItem; segments: LineSegment[] }[] = [];

  for (const component of getConnectedLineGroups(axisLines)) {
    const horizontal = component.filter(
      (line) => line.orientation === "horizontal",
    );
    const vertical = component.filter(
      (line) => line.orientation === "vertical",
    );
    const xPositions = getUniquePositions(
      vertical.map((line) => line.position),
    );
    const yPositions = getUniquePositions(
      horizontal.map((line) => line.position),
    );

    if (
      xPositions.length < 2 ||
      yPositions.length < 2 ||
      xPositions.length > 40 ||
      yPositions.length > 40
    ) {
      continue;
    }

    const left = xPositions[0];
    const right = xPositions[xPositions.length - 1];
    const top = yPositions[0];
    const bottom = yPositions[yPositions.length - 1];
    const hasFullGrid =
      xPositions.every((x) =>
        coversRange(vertical, x, top, bottom),
      ) &&
      yPositions.every((y) =>
        coversRange(horizontal, y, left, right),
      );
    if (!hasFullGrid) {
      continue;
    }

    const cells = Array.from({ length: yPositions.length - 1 }, () =>
      Array.from({ length: xPositions.length - 1 }, () => [] as TextItem[]),
    );

    for (const item of textItems) {
      const cell = findTextCell(item, xPositions, yPositions);
      if (cell) {
        cells[cell.row][cell.column].push(item);
      }
    }

    const filledCells = cells.flat().filter((cell) => cell.length > 0).length;
    if (filledCells < 2) {
      continue;
    }

    candidates.push({
      table: {
        xPositions,
        yPositions,
        cells,
        verticalBorders: cells.map((_, row) =>
          xPositions.map((x) =>
            getBorderAt(
              vertical,
              x,
              (yPositions[row] + yPositions[row + 1]) / 2,
            ),
          ),
        ),
        horizontalBorders: yPositions.map((y) =>
          xPositions.slice(0, -1).map((_, column) =>
            getBorderAt(
              horizontal,
              y,
              (xPositions[column] + xPositions[column + 1]) / 2,
            ),
          ),
        ),
      },
      segments: component,
    });
  }

  return candidates;
}

// Groups axis-aligned lines that meet or continue along the same edge.
function getConnectedLineGroups(lines: AxisLine[]): AxisLine[][] {
  const groups: AxisLine[][] = [];
  const unvisited = new Set(lines);

  while (unvisited.size > 0) {
    const first = unvisited.values().next().value as AxisLine;
    const group: AxisLine[] = [];
    const pending = [first];
    unvisited.delete(first);

    while (pending.length > 0) {
      const current = pending.pop()!;
      group.push(current);

      for (const candidate of unvisited) {
        if (linesMeet(current, candidate)) {
          unvisited.delete(candidate);
          pending.push(candidate);
        }
      }
    }

    groups.push(group);
  }

  return groups;
}

// Checks whether two axis-aligned segments meet or share a continuous edge.
function linesMeet(left: AxisLine, right: AxisLine) {
  const tolerance = 1;
  if (left.orientation === right.orientation) {
    return (
      Math.abs(left.position - right.position) <= tolerance &&
      left.start <= right.end + tolerance &&
      right.start <= left.end + tolerance
    );
  }

  const horizontal =
    left.orientation === "horizontal" ? left : right;
  const vertical =
    left.orientation === "vertical" ? left : right;

  return (
    vertical.position >= horizontal.start - tolerance &&
    vertical.position <= horizontal.end + tolerance &&
    horizontal.position >= vertical.start - tolerance &&
    horizontal.position <= vertical.end + tolerance
  );
}

// Merges nearby line coordinates into stable table row and column boundaries.
function getUniquePositions(positions: number[]) {
  const sorted = positions.sort((left, right) => left - right);
  const groups: number[][] = [];

  for (const position of sorted) {
    const group = groups[groups.length - 1];
    if (!group || position - group[group.length - 1] > 1) {
      groups.push([position]);
    } else {
      group.push(position);
    }
  }

  return groups.map(
    (group) => group.reduce((sum, position) => sum + position, 0) / group.length,
  );
}

// Checks whether line segments cover the full length of one grid boundary.
function coversRange(
  lines: AxisLine[],
  position: number,
  start: number,
  end: number,
) {
  const intervals = lines
    .filter((line) => Math.abs(line.position - position) <= 1)
    .map((line) => [line.start, line.end] as const)
    .sort((left, right) => left[0] - right[0]);
  let coveredTo = start;

  for (const [lineStart, lineEnd] of intervals) {
    if (lineStart > coveredTo + 1) {
      return false;
    }
    coveredTo = Math.max(coveredTo, lineEnd);
    if (coveredTo >= end - 1) {
      return true;
    }
  }

  return false;
}

// Assigns text only when its full bounds fit inside one table cell.
function findTextCell(
  item: TextItem,
  xPositions: number[],
  yPositions: number[],
) {
  const tolerance = 1.5;

  for (let row = 0; row < yPositions.length - 1; row += 1) {
    const top = yPositions[row];
    const bottom = yPositions[row + 1];
    if (
      item.y < top - tolerance ||
      item.y + item.fontSize > bottom + tolerance
    ) {
      continue;
    }

    for (let column = 0; column < xPositions.length - 1; column += 1) {
      const left = xPositions[column];
      const right = xPositions[column + 1];
      if (
        item.x >= left - tolerance &&
        item.x + item.width <= right + tolerance
      ) {
        return { row, column };
      }
    }
  }

  return null;
}

// Finds the color and width of a grid line at one cell edge.
function getBorderAt(
  lines: AxisLine[],
  position: number,
  midpoint: number,
): TableBorder | null {
  const line = lines
    .filter(
      (candidate) =>
        Math.abs(candidate.position - position) <= 1 &&
        midpoint >= candidate.start - 1 &&
        midpoint <= candidate.end + 1,
    )
    .sort((left, right) => right.width - left.width)[0];

  return line ? { color: line.color, width: line.width } : null;
}

// Flattens PDF.js path commands, which may be split across typed arrays.
function getPathCommands(
  pathData: ArrayLike<number> | ArrayLike<ArrayLike<number>>,
): number[] {
  if (typeof pathData[0] === "number") {
    return Array.from(pathData as ArrayLike<number>);
  }

  const commandGroups = pathData as ArrayLike<ArrayLike<number>>;
  const commands: number[] = [];

  for (let groupIndex = 0; groupIndex < commandGroups.length; groupIndex += 1) {
    const group = commandGroups[groupIndex];
    for (let commandIndex = 0; commandIndex < group.length; commandIndex += 1) {
      commands.push(group[commandIndex]);
    }
  }

  return commands;
}

// Converts collected vector paths into a transparent page-sized PNG.
async function createVectorImage(
  paths: string[],
  viewport: { width: number; height: number },
): Promise<Uint8Array | null> {
  if (paths.length === 0) {
    return null;
  }

  const pixelWidth = Math.ceil(viewport.width * (96 / 72));
  const pixelHeight = Math.ceil(viewport.height * (96 / 72));
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${pixelWidth}" height="${pixelHeight}" viewBox="0 0 ${viewport.width} ${viewport.height}">${paths.join("")}</svg>`;
  const png = await sharp(Buffer.from(svg)).png().toBuffer();

  return new Uint8Array(png);
}

// Detects straight path segments that can form Word table borders.
function getPathLineSegments(data: ArrayLike<number>, transform: Matrix) {
  const segments: Omit<
    LineSegment,
    "color" | "width" | "segmentId"
  >[] = [];
  let current: { x: number; y: number } | null = null;
  let start: { x: number; y: number } | null = null;
  let index = 0;

  while (index < data.length) {
    const operation = data[index++];
    if (operation === 0) {
      current = applyMatrix(transform, data[index++], data[index++]);
      start = current;
    } else if (operation === 1 && current) {
      const end = applyMatrix(transform, data[index++], data[index++]);
      segments.push({
        x1: current.x,
        y1: current.y,
        x2: end.x,
        y2: end.y,
      });
      current = end;
    } else if (operation === 4 && current && start) {
      segments.push({
        x1: current.x,
        y1: current.y,
        x2: start.x,
        y2: start.y,
      });
      current = start;
    } else {
      return null;
    }
  }

  return segments;
}

// Returns the scale applied by a page or graphics transform.
function getTransformScale(transform: Matrix) {
  return Math.sqrt(
    Math.abs(transform[0] * transform[3] - transform[1] * transform[2]),
  );
}

// Checks whether a PDF path operation paints a stroke.
function hasStrokeOperator(operator: number) {
  return [
    OPS.stroke,
    OPS.closeStroke,
    OPS.fillStroke,
    OPS.eoFillStroke,
    OPS.closeFillStroke,
    OPS.closeEOFillStroke,
  ].includes(operator);
}

// Checks whether a PDF path operation paints a fill.
function hasFillOperator(operator: number) {
  return [
    OPS.fill,
    OPS.eoFill,
    OPS.fillStroke,
    OPS.eoFillStroke,
    OPS.closeFillStroke,
    OPS.closeEOFillStroke,
  ].includes(operator);
}

// Converts PDF path commands to SVG commands in top-left page coordinates.
function createSvgPath(data: ArrayLike<number>, transform: Matrix) {
  const commands: string[] = [];
  let index = 0;

  while (index < data.length) {
    const operation = data[index++];

    if (operation === 0 || operation === 1) {
      const x = data[index++];
      const y = data[index++];
      const point = applyMatrix(transform, x, y);
      commands.push(
        `${operation === 0 ? "M" : "L"} ${formatSvgNumber(point.x)} ${formatSvgNumber(point.y)}`,
      );
    } else if (operation === 2) {
      const first = applyMatrix(transform, data[index++], data[index++]);
      const second = applyMatrix(transform, data[index++], data[index++]);
      const end = applyMatrix(transform, data[index++], data[index++]);
      commands.push(
        `C ${formatSvgNumber(first.x)} ${formatSvgNumber(first.y)} ${formatSvgNumber(second.x)} ${formatSvgNumber(second.y)} ${formatSvgNumber(end.x)} ${formatSvgNumber(end.y)}`,
      );
    } else if (operation === 3) {
      const control = applyMatrix(transform, data[index++], data[index++]);
      const end = applyMatrix(transform, data[index++], data[index++]);
      commands.push(
        `Q ${formatSvgNumber(control.x)} ${formatSvgNumber(control.y)} ${formatSvgNumber(end.x)} ${formatSvgNumber(end.y)}`,
      );
    } else if (operation === 4) {
      commands.push("Z");
    } else {
      throw new Error("This PDF contains an unsupported drawing command.");
    }
  }

  return commands.join(" ");
}

// Chooses PDF path fill and stroke styles for an SVG path.
function createSvgPathStyle(
  operator: number,
  state: GraphicsState,
  transform: Matrix,
) {
  const strokes = [
    OPS.stroke,
    OPS.closeStroke,
    OPS.fillStroke,
    OPS.eoFillStroke,
    OPS.closeFillStroke,
    OPS.closeEOFillStroke,
  ];
  const fills = [
    OPS.fill,
    OPS.eoFill,
    OPS.fillStroke,
    OPS.eoFillStroke,
    OPS.closeFillStroke,
    OPS.closeEOFillStroke,
  ];
  const hasStroke = strokes.includes(operator) && state.strokeColor !== "none";
  const hasFill = fills.includes(operator) && state.fillColor !== "none";

  if (!hasStroke && !hasFill) {
    return "";
  }

  const scale = Math.sqrt(
    Math.abs(transform[0] * transform[3] - transform[1] * transform[2]),
  );
  const attributes = [
    `fill="${hasFill ? state.fillColor : "none"}"`,
    `stroke="${hasStroke ? state.strokeColor : "none"}"`,
    `stroke-width="${formatSvgNumber(state.lineWidth * scale)}"`,
    `stroke-linecap="${["butt", "round", "square"][state.lineCap] ?? "butt"}"`,
    `stroke-linejoin="${["miter", "round", "bevel"][state.lineJoin] ?? "miter"}"`,
  ];

  if (state.dashArray.length > 0) {
    attributes.push(
      `stroke-dasharray="${state.dashArray.map(formatSvgNumber).join(" ")}"`,
      `stroke-dashoffset="${formatSvgNumber(state.dashPhase)}"`,
    );
  }
  if (operator === OPS.eoFill || operator === OPS.eoFillStroke || operator === OPS.closeEOFillStroke) {
    attributes.push('fill-rule="evenodd"');
  }

  return attributes.join(" ");
}

// Limits SVG path coordinate precision to a fraction of a point.
function formatSvgNumber(value: number) {
  return Number(value.toFixed(3));
}

// Gets an image object that PDF.js has resolved for the page.
function readImageObject(page: PDFPageProxy, id: string): Promise<PdfImage> {
  return new Promise((resolve, reject) => {
    const objects = id.startsWith("g_") ? page.commonObjs : page.objs;
    if (objects.has(id)) {
      resolve(objects.get(id) as PdfImage);
      return;
    }

    objects.get(id, resolve, reject);
  });
}

// Converts PDF image pixels to PNG and records the image's page position.
async function addImage(
  images: ImageItem[],
  image: PdfImage,
  transform: Matrix,
  viewport: { transform: number[]; height: number },
) {
  if (!image.data || !image.width || !image.height) {
    throw new Error("An image in this PDF could not be read.");
  }

  const pixelCount = image.width * image.height;
  const channelCount = image.data.byteLength / pixelCount;
  if (
    channelCount !== 1 &&
    channelCount !== 2 &&
    channelCount !== 3 &&
    channelCount !== 4
  ) {
    throw new Error("An image in this PDF has an unsupported pixel format.");
  }

  const pixels = Buffer.from(
    image.data.buffer,
    image.data.byteOffset,
    image.data.byteLength,
  );
  const png = await sharp(pixels, {
    raw: {
      width: image.width,
      height: image.height,
      channels: channelCount,
    },
  })
    .png()
    .toBuffer();

  const imageTransform = multiplyMatrices(transform, [1, 0, 0, -1, 0, 1]);
  const pageTransform = multiplyMatrices(
    viewport.transform as Matrix,
    imageTransform,
  );
  const bounds = getBounds(pageTransform, 0, 0, 1, 1);

  images.push({
    data: new Uint8Array(png),
    x: bounds.x,
    y: bounds.y,
    width: bounds.width,
    height: bounds.height,
  });
}

// Multiplies two six-value PDF transformation matrices.
function multiplyMatrices(left: Matrix, right: Matrix): Matrix {
  return [
    left[0] * right[0] + left[2] * right[1],
    left[1] * right[0] + left[3] * right[1],
    left[0] * right[2] + left[2] * right[3],
    left[1] * right[2] + left[3] * right[3],
    left[0] * right[4] + left[2] * right[5] + left[4],
    left[1] * right[4] + left[3] * right[5] + left[5],
  ];
}

// Finds the top-left position and size of a transformed rectangle.
function getBounds(
  transform: Matrix,
  x: number,
  y: number,
  width: number,
  height: number,
) {
  const corners = [
    applyMatrix(transform, x, y),
    applyMatrix(transform, x + width, y),
    applyMatrix(transform, x, y + height),
    applyMatrix(transform, x + width, y + height),
  ];
  const xValues = corners.map((corner) => corner.x);
  const yValues = corners.map((corner) => corner.y);
  const left = Math.min(...xValues);
  const top = Math.min(...yValues);

  return {
    x: left,
    y: top,
    width: Math.max(...xValues) - left,
    height: Math.max(...yValues) - top,
  };
}

// Applies a transformation matrix to one point.
function applyMatrix(transform: Matrix, x: number, y: number) {
  return {
    x: transform[0] * x + transform[2] * y + transform[4],
    y: transform[1] * x + transform[3] * y + transform[5],
  };
}
