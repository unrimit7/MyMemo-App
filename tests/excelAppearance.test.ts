import { describe, it, expect } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { dataUrlToUniverWorkbook, snapshotDrawings, univerSnapshotToDataUrl, DRAWING_RESOURCE } from '../src/utils/univerAdapter';
import { parseExcelWorkbookWithStyles, renderExcelTableHtml } from '../src/utils/excelViewer';
import { detectExcelUnsupportedFeatures } from '../src/utils/excelLossDetector';
import { colWidthToPx, maxDigitWidth, pxToColWidth } from '../src/utils/excelMetrics';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const XLSX_PREFIX = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,';

/** 한셀 양식처럼 만든 파일: 너비·높이는 시트 기본값만, 격자선 숨김, 배율 60%, 내장 날짜, 병합 바깥 테두리, 로고 그림 */
async function hancellLikeForm(): Promise<string> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('양식', {
    properties: { defaultColWidth: 4.375, defaultRowHeight: 30 },
    views: [{ showGridLines: false, zoomScale: 60 } as any],
  });
  ws.getCell('A1').value = '신청서';
  for (const a of ['A1', 'B1', 'C1']) ws.getCell(a).border = { top: { style: 'medium' } };
  ws.getCell('C1').border = { top: { style: 'medium' }, right: { style: 'medium' } };
  (ws as any).mergeCellsWithoutStyle('A1:C1');
  ws.getCell('A2').value = new Date(Date.UTC(2026, 11, 29));
  ws.getCell('A2').numFmt = 'mm-dd-yy';
  ws.getCell('D2').value = '글자';
  ws.getRow(2).height = 21.75;
  const id = wb.addImage({ base64: PNG, extension: 'png' });
  ws.addImage(id, {
    tl: { nativeCol: 1, nativeColOff: 95250, nativeRow: 3, nativeRowOff: 0 },
    br: { nativeCol: 3, nativeColOff: 0, nativeRow: 4, nativeRowOff: 190500 },
    editAs: 'oneCell',
  } as any);
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const styles = await zip.file('xl/styles.xml')!.async('string');
  zip.file('xl/styles.xml', styles.replace(/<name val="Calibri"\/>/, '<name val="나눔고딕"/>'));
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  zip.file('xl/worksheets/sheet1.xml', sheet.replace('<row r="1"', '<row r="1" customHeight="1"'));
  return XLSX_PREFIX + (await zip.generateAsync({ type: 'base64' }));
}

async function reopen(dataUrl: string) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(Buffer.from(dataUrl.split(',')[1], 'base64') as any);
  return wb.worksheets[0];
}

describe('엑셀·한셀과 같은 모양으로 표시', () => {
  it('열 너비 규칙: Calibri 11은 7px, 나눔고딕 11은 8px 기준이고 되돌려도 같은 값', () => {
    expect(maxDigitWidth('Calibri', 11)).toBe(7);
    expect(maxDigitWidth('맑은 고딕', 11)).toBe(8);
    expect(colWidthToPx(9.140625, 7)).toBe(64);
    expect(colWidthToPx(4.375, 8)).toBe(35);
    for (let px = 5; px < 400; px++) expect(colWidthToPx(pxToColWidth(px, 8), 8)).toBe(px);
  });

  it('편집기: 기본 크기·격자선·배율·날짜 형식·그림을 파일대로 읽는다', async () => {
    const snap = await dataUrlToUniverWorkbook(await hancellLikeForm(), 't');
    const sheet = snap.sheets[snap.sheetOrder[0]];
    expect(sheet.defaultColumnWidth).toBe(35);
    expect(sheet.defaultRowHeight).toBe(40);
    expect(sheet.rowData![0].h).toBe(40);
    expect(sheet.rowData![1].h).toBe(29);
    expect(sheet.showGridlines).toBe(0);
    expect(sheet.zoomRatio).toBe(0.6);
    const a2 = snap.styles[sheet.cellData![1][0].s as string]!;
    expect(a2.n?.pattern).toBe('yyyy-mm-dd');
    const pics = Object.values(snapshotDrawings(snap)![snap.sheetOrder[0]].data!);
    expect(pics).toHaveLength(1);
    expect(pics[0].transform).toMatchObject({ left: 45, top: 109, width: 60, height: 60 });
  });

  it('바꾸지 않고 저장하면 크기·날짜 형식·그림·병합 바깥 테두리가 그대로다', async () => {
    const src = await hancellLikeForm();
    const snap = await dataUrlToUniverWorkbook(src, 't');
    const ws = await reopen(await univerSnapshotToDataUrl(snap, 'xlsx', 'exceljs', src));
    expect(ws.properties.defaultColWidth).toBe(4.375);
    expect(ws.properties.defaultRowHeight).toBe(30);
    expect(ws.getRow(2).height).toBe(21.75);
    expect(ws.getCell('A2').numFmt).toBe('mm-dd-yy');
    expect(ws.getCell('C1').border?.right?.style).toBe('medium');
    expect(ws.getCell('A1').border?.right?.style).toBeUndefined();
    expect(ws.views[0].showGridLines).toBe(false);
    expect(ws.getImages()).toHaveLength(1);
    expect(ws.getImages()[0].range.tl.nativeColOff).toBe(95250);
  });

  it('그림을 옮기거나 지우거나 새로 넣으면 저장 파일에 반영된다', async () => {
    const src = await hancellLikeForm();
    const edit = async (fn: (data: Record<string, any>) => void) => {
      const snap = await dataUrlToUniverWorkbook(src, 't');
      const all = snapshotDrawings(snap)!;
      fn(all[snap.sheetOrder[0]].data!);
      snap.resources = [{ name: DRAWING_RESOURCE, data: JSON.stringify(all) }];
      return (await reopen(await univerSnapshotToDataUrl(snap, 'xlsx', 'exceljs', src))).getImages();
    };
    const moved = await edit((d) => {
      d.xlsx_image_0.sheetTransform.from.row = 7;
      d.xlsx_image_0.sheetTransform.to.row = 8;
    });
    expect(moved[0].range.tl.nativeRow).toBe(7);
    expect(moved[0].range.br.nativeRow).toBe(8);
    expect(await edit((d) => delete d.xlsx_image_0)).toHaveLength(0);
    const added = await edit((d) => {
      d.pasted = { ...d.xlsx_image_0, drawingId: 'pasted' };
    });
    expect(added).toHaveLength(2);
  });

  it('크기 규칙이 바뀌기 전의 임시본을 저장해도 열 너비·행 높이가 바뀌지 않는다', async () => {
    const src = await hancellLikeForm();
    const snap = await dataUrlToUniverWorkbook(src, 't');
    const sheet = snap.sheets[snap.sheetOrder[0]];
    delete (snap as any).custom;
    delete snap.resources;
    sheet.columnData = { 0: { w: 88 }, 1: { w: 88 } };
    sheet.rowData = { 0: { h: 40 }, 1: { h: 29 } };
    const ws = await reopen(await univerSnapshotToDataUrl(snap, 'xlsx', 'exceljs', src));
    expect(ws.getColumn(2).width).toBeUndefined();
    expect(ws.getRow(2).height).toBe(21.75);
    expect(ws.getImages()).toHaveLength(1);
  });

  it('미리보기: 기본 너비·높이, 글꼴, 병합 바깥 테두리, 그림을 그리고 격자선은 숨긴다', async () => {
    const parsed = await parseExcelWorkbookWithStyles(await hancellLikeForm());
    const { tableHeaderHtml, tableBodyHtml, totalRows } = renderExcelTableHtml(parsed, '양식', 50);
    expect(tableHeaderHtml).toContain('width: 35px');
    expect(tableBodyHtml).toContain('height: 40px');
    expect(tableBodyHtml).toContain('2026-12-29');
    expect(tableBodyHtml).toContain('border-right: 2px solid #000000');
    expect(tableBodyHtml).toContain('<img src="data:image/png;base64,');
    expect(tableBodyHtml).toContain('border-top: none');
    expect(totalRows).toBe(5);
  });
});

describe('저장 전 손실 경고', () => {
  it('셀 위의 일반 그림은 보존 대상, 도형이 섞이면 손실 대상으로 구분한다', async () => {
    const src = await hancellLikeForm();
    expect((await detectExcelUnsupportedFeatures(src)).hasUnpreservedDrawings).toBe(false);
    const zip = await JSZip.loadAsync(src.split(',')[1], { base64: true });
    const xml = await zip.file('xl/drawings/drawing1.xml')!.async('string');
    zip.file('xl/drawings/drawing1.xml', xml.replace('</xdr:wsDr>', '<xdr:twoCellAnchor><xdr:sp></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>'));
    const withShape = XLSX_PREFIX + (await zip.generateAsync({ type: 'base64' }));
    expect((await detectExcelUnsupportedFeatures(withShape)).hasUnpreservedDrawings).toBe(true);
  });
});
