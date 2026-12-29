import type { Workbook, Worksheet } from 'exceljs';

/**
 * 엑셀·한셀의 크기 단위(열 너비=글자 수, 행 높이=pt)를 화면 px로 바꾸는 공통 규칙.
 * 편집기, 미리보기, 저장이 모두 같은 규칙을 써야 "크기를 바꾸지 않은 열"을 정확히 가려낼 수 있다.
 */
export interface SheetMetrics {
  /** 기본 글꼴에서 가장 넓은 숫자의 폭(px). 열 너비 1의 크기 */
  mdw: number;
  defaultColPx: number;
  defaultRowPx: number;
}

const EMU_PER_PX = 9525;

/** 기본 글꼴의 숫자 폭(px, 96dpi). 예: Calibri 11 → 7, 맑은 고딕·나눔고딕·돋움 11 → 8 */
export function maxDigitWidth(fontName?: string | null, sizePt?: number | null): number {
  const px = ((sizePt || 11) * 96) / 72;
  const ratio = /calibri|times|cambria|aptos narrow/i.test(fontName || 'Calibri') ? 0.507 : 0.55;
  return Math.max(1, Math.round(px * ratio));
}

/** 파일의 width 값(여백 포함) → px. 예: 숫자 폭 8px일 때 4.375 → 35px */
export function colWidthToPx(width: number, mdw: number): number {
  return Math.trunc(((256 * width + Math.trunc(128 / mdw)) / 256) * mdw);
}

export function pxToColWidth(px: number, mdw: number): number {
  return Math.max(0.1, Math.round((px / mdw) * 10000) / 10000);
}

export function rowHeightToPx(pt: number): number {
  return Math.round((pt * 4) / 3);
}

/** 높이가 적혀 있지 않은 행은 엑셀이 열 때 가장 큰 글자에 맞춘다 (11pt → 20px, 14pt → 25px) */
export function autoRowPx(maxFontPt: number, defaultPx: number): number {
  return Math.max(defaultPx, Math.ceil(((maxFontPt * 4) / 3) * 1.33));
}

export function pxToRowHeight(px: number): number {
  return Math.round(px * 0.75 * 100) / 100;
}

/** styles.xml의 첫 글꼴이 통합 문서의 기본 글꼴이다 */
export function workbookDigitWidth(stylesXml: string | undefined): number {
  const block = stylesXml?.match(/<(?:x:)?font>[\s\S]*?<\/(?:x:)?font>/)?.[0] || '';
  const name = block.match(/<(?:x:)?name\s+val="([^"]+)"/)?.[1];
  const size = parseFloat(block.match(/<(?:x:)?sz\s+val="([^"]+)"/)?.[1] || '');
  return maxDigitWidth(name, Number.isFinite(size) ? size : 11);
}

export function sheetMetrics(ws: Worksheet, mdw: number): SheetMetrics {
  const props = (ws.properties || {}) as { defaultColWidth?: number; defaultRowHeight?: number };
  const hasWidths = (ws.columns || []).some((c) => c?.width);
  return {
    mdw,
    // 기본 너비를 적지 않은 파일: 숫자 8자 + 여백 5px, 8px 단위로 올림 (Calibri 64px, 맑은 고딕 72px).
    // 너비 정보가 아예 없는 파일(프로그램이 만든 표 등)은 정해진 모양이 없으므로 읽기 편한 88px로 보여 준다
    defaultColPx: props.defaultColWidth
      ? Math.max(1, colWidthToPx(props.defaultColWidth, mdw))
      : hasWidths ? Math.ceil((8 * mdw + 5) / 8) * 8 : 88,
    defaultRowPx: rowHeightToPx(props.defaultRowHeight || 15),
  };
}

/**
 * 내장 날짜 형식(14·22번)은 나라별 기본 모양으로 표시되는 형식이라 파일에는 미국식 코드로 읽힌다.
 * 한국어 엑셀·한셀처럼 연-월-일로 표시한다.
 */
export function localizeNumFmt(numFmt?: string): string | undefined {
  if (numFmt === 'mm-dd-yy') return 'yyyy-mm-dd';
  if (numFmt === 'm/d/yy "h":mm') return 'yyyy-mm-dd h:mm';
  return numFmt;
}

export interface CellAnchor {
  column: number;
  columnOffset: number;
  row: number;
  rowOffset: number;
}

export interface SheetImage {
  id: string;
  /** ws.getImages() 안에서의 순서 */
  index: number;
  dataUrl: string;
  from: CellAnchor;
  to: CellAnchor;
  left: number;
  top: number;
  width: number;
  height: number;
}

const IMAGE_MIME: Record<string, string> = {
  png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', gif: 'image/gif',
  bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml',
};

function toBase64(bytes: Uint8Array): string {
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return btoa(bin);
}

/** 시트 위에 놓인 그림(로고 등)의 위치와 내용을 읽는다. 브라우저가 못 그리는 형식(emf 등)은 제외 */
export function readSheetImages(wb: Workbook, ws: Worksheet, m: SheetMetrics): SheetImage[] {
  const colPx = (c: number) => {
    const col = ws.getColumn(c + 1);
    return col.hidden ? 0 : col.width ? colWidthToPx(col.width, m.mdw) : m.defaultColPx;
  };
  const rowPx = (r: number) => {
    const row = ws.findRow(r + 1);
    return row?.hidden ? 0 : row?.height ? rowHeightToPx(row.height) : m.defaultRowPx;
  };
  const sum = (n: number, size: (i: number) => number) => {
    let total = 0;
    for (let i = 0; i < n; i++) total += size(i);
    return total;
  };
  const locate = (px: number, size: (i: number) => number, max: number): [number, number] => {
    let i = 0;
    let rest = px;
    while (i < max && rest >= size(i)) rest -= size(i++);
    return [i, rest];
  };

  const out: SheetImage[] = [];
  ws.getImages().forEach((img, index) => {
    const media = wb.getImage(Number(img.imageId)) as unknown as { buffer?: Uint8Array; extension?: string };
    const mime = IMAGE_MIME[(media?.extension || '').toLowerCase()];
    const range = img.range as any;
    if (!mime || !media.buffer || !range?.tl) return;

    const from: CellAnchor = {
      column: range.tl.nativeCol,
      columnOffset: range.tl.nativeColOff / EMU_PER_PX,
      row: range.tl.nativeRow,
      rowOffset: range.tl.nativeRowOff / EMU_PER_PX,
    };
    const left = sum(from.column, colPx) + from.columnOffset;
    const top = sum(from.row, rowPx) + from.rowOffset;
    let to: CellAnchor;
    if (range.br) {
      to = {
        column: range.br.nativeCol,
        columnOffset: range.br.nativeColOff / EMU_PER_PX,
        row: range.br.nativeRow,
        rowOffset: range.br.nativeRowOff / EMU_PER_PX,
      };
    } else {
      const [column, columnOffset] = locate(left + (range.ext?.width || 0), colPx, 16383);
      const [row, rowOffset] = locate(top + (range.ext?.height || 0), rowPx, 1048575);
      to = { column, columnOffset, row, rowOffset };
    }
    const width = sum(to.column, colPx) + to.columnOffset - left;
    const height = sum(to.row, rowPx) + to.rowOffset - top;
    if (width <= 0 || height <= 0) return;

    out.push({
      id: `xlsx_image_${index}`,
      index,
      dataUrl: `data:${mime};base64,${toBase64(new Uint8Array(media.buffer))}`,
      from, to, left, top, width, height,
    });
  });
  return out;
}

function sameAnchor(a: CellAnchor, b: CellAnchor): boolean {
  return (
    a.column === b.column && a.row === b.row &&
    Math.abs(a.columnOffset - b.columnOffset) < 1 && Math.abs(a.rowOffset - b.rowOffset) < 1
  );
}

/** 편집기에서 옮기거나 지우거나 붙여 넣은 그림을 저장할 워크시트에 반영한다. 그대로인 그림은 건드리지 않는다 */
export function applySheetImages(
  wb: Workbook,
  ws: Worksheet,
  original: SheetImage[],
  drawings: Record<string, any>
): void {
  const media = (ws as any)._media as any[];
  const images = ws.getImages() as any[];
  const native = (a: CellAnchor) => ({
    nativeCol: a.column,
    nativeColOff: Math.round(a.columnOffset * EMU_PER_PX),
    nativeRow: a.row,
    nativeRowOff: Math.round(a.rowOffset * EMU_PER_PX),
  });

  const removed: any[] = [];
  for (const o of original) {
    const now = drawings[o.id];
    const image = images[o.index];
    if (!now) {
      removed.push(image);
    } else if (now.sheetTransform && !(sameAnchor(now.sheetTransform.from, o.from) && sameAnchor(now.sheetTransform.to, o.to))) {
      Object.assign(image.range.tl, native(now.sheetTransform.from));
      if (image.range.br) Object.assign(image.range.br, native(now.sheetTransform.to));
      else if (now.transform) image.range.ext = { width: now.transform.width, height: now.transform.height };
    }
  }
  if (removed.length > 0) (ws as any)._media = media.filter((x) => !removed.includes(x));

  const known = new Set(original.map((o) => o.id));
  for (const d of Object.values(drawings)) {
    const kind = typeof d?.source === 'string' && d.source.match(/^data:image\/(png|jpeg|gif);base64,/)?.[1];
    if (known.has(d?.drawingId) || !kind || !d.sheetTransform) continue;
    const imageId = wb.addImage({ base64: d.source, extension: kind as 'png' | 'jpeg' | 'gif' });
    ws.addImage(imageId, { tl: native(d.sheetTransform.from), br: native(d.sheetTransform.to), editAs: 'oneCell' } as any);
  }
}
