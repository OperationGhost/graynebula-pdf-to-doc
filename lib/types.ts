export type TextItem = {
  text: string;
  x: number;
  y: number;
  width: number;
  fontSize: number;
  fontName: string;
  bold: boolean;
  italic: boolean;
};

export type ImageItem = {
  data: Uint8Array;
  x: number;
  y: number;
  width: number;
  height: number;
};

export type TableBorder = {
  color: string;
  width: number;
};

export type TableItem = {
  xPositions: number[];
  yPositions: number[];
  cells: TextItem[][][];
  verticalBorders: (TableBorder | null)[][];
  horizontalBorders: (TableBorder | null)[][];
};

export type PageData = {
  width: number;
  height: number;
  textItems: TextItem[];
  imageItems: ImageItem[];
  tables: TableItem[];
  vectorImage: Uint8Array | null;
};
