// @vitest-environment jsdom
// 첨부 문서만 인쇄: 용지·배율·쪽 나누기 규칙과, 글꼴이 없는 PC에서 쓸 글꼴 순서의 회귀 테스트
import { describe, it, expect } from 'vitest';
import ExcelJS from 'exceljs';
import { parseExcelWorkbookWithStyles } from '../src/utils/excelViewer';
import { buildSheetPrintPages, evenSideMargins, hasUnevenSideMargins, headerFooterText, paginate, parsePrintAreas } from '../src/utils/excelPrint';
import { placeOnPaper, withBundledFont } from '../src/utils/printAttachment';

async function pagesOf(make: (ws: ExcelJS.Worksheet) => void) {
  const wb = new ExcelJS.Workbook();
  make(wb.addWorksheet('S'));
  const data = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await wb.xlsx.writeBuffer()).toString('base64')}`;
  return buildSheetPrintPages(await parseExcelWorkbookWithStyles(data), 'S', 'S.xlsx');
}
const scaleOf = (html: string) => Number(html.match(/scale\(([\d.]+)\)/)![1]);

describe('엑셀 첨부 인쇄', () => {
  it('쪽 나누기: 들어가는 만큼 자르고, 지정한 위치에서도 나눈다', () => {
    expect(paginate([10, 10, 10, 10, 10], 25)).toEqual([[0, 2], [2, 4], [4, 5]]);
    expect(paginate([10, 10, 10], 100, new Set([1]))).toEqual([[0, 1], [1, 3]]);
    expect(paginate([500], 100)).toEqual([[0, 1]]);
  });

  it('인쇄 영역과 머리글·바닥글 코드를 읽는다', () => {
    expect(parsePrintAreas("'시트 1'!$B$2:$AA$10")).toEqual([{ s: { r: 1, c: 1 }, e: { r: 9, c: 26 } }]);
    expect(headerFooterText('&L&"굴림,보통"&10이름&C&P/&N&R&A', { page: 2, pages: 3, sheet: 'S', file: 'f', now: new Date() })).toEqual(['이름', '2/3', 'S']);
  });

  it('용지 방향과 지정 배율을 지킨다', async () => {
    const [p] = await pagesOf((ws) => { ws.getCell('A1').value = '가'; ws.pageSetup = { paperSize: 9, orientation: 'landscape', scale: 70 }; });
    expect([p.widthMm, p.heightMm, scaleOf(p.html)]).toEqual([297, 210, 0.7]);
  });

  it('한 쪽에 맞춤이면 긴 표도 한 쪽, 아니면 여러 쪽', async () => {
    const fill = (ws: ExcelJS.Worksheet) => { for (let i = 1; i <= 120; i++) ws.addRow([i]); };
    expect(await pagesOf((ws) => { fill(ws); ws.pageSetup.fitToPage = true; })).toHaveLength(1);
    expect((await pagesOf(fill)).length).toBeGreaterThan(1);
  });

  it('배율을 정하지 않은 넓은 표는 폭에 맞춰 줄인다', async () => {
    const pages = await pagesOf((ws) => { ws.columns = Array.from({ length: 8 }, () => ({ width: 15 })); ws.addRow(Array(8).fill('가')); });
    expect(pages).toHaveLength(1);
    expect(scaleOf(pages[0].html)).toBeLessThan(1);
  });

  it('숨긴 행과 인쇄 영역 밖은 나오지 않고, 특수 문자는 글자 그대로 나온다', async () => {
    const [p] = await pagesOf((ws) => {
      ws.getCell('A1').value = '<b>보임</b>'; ws.getCell('A2').value = '숨김'; ws.getCell('A9').value = '바깥';
      ws.getRow(2).hidden = true;
      ws.pageSetup.printArea = 'A1:B4';
    });
    expect(p.html).toContain('&#60;b&#62;보임');
    expect(p.html).not.toMatch(/숨김|바깥/);
  });

  it('계산 결과가 0인 수식은 수식 글자가 아니라 0으로 나온다', async () => {
    const [p] = await pagesOf((ws) => { ws.getCell('A1').value = { formula: 'IF(B1>1,3,IF(B1>0,2,0))', result: 0 } as any; });
    expect(p.html).not.toContain('IF(');
    expect(p.html).toContain('>0<');
  });

  it('좌우 여백이 다르면 알아보고, 가운데 맞춤은 인쇄 폭을 바꾸지 않는다', () => {
    const margins = { left: 1.16, right: 0.4, top: 0.4, bottom: 0.4, header: 0.3, footer: 0.3 };
    expect(hasUnevenSideMargins({ margins })).toBe(true);
    expect(hasUnevenSideMargins({ margins: { ...margins, right: 1.12 } })).toBe(false);
    const even = evenSideMargins({ margins });
    expect(even.margins!.left).toBeCloseTo(0.78);
    expect(even.margins!.right).toBeCloseTo(0.78);
    expect(even.margins!.top).toBe(0.4);
    expect(margins.left).toBe(1.16);
  });

  it('빈 시트는 쪽이 없다', async () => {
    expect(await pagesOf(() => {})).toEqual([]);
  });
});

describe('PDF 쪽을 종이에 놓기', () => {
  it('A4·Letter는 그대로, 발표 자료 크기는 A4 가운데, 큰 도면은 A4에 맞춰 줄인다', () => {
    expect(placeOnPaper(209.9, 297.04)).toEqual({ paper: [210, 297], left: 0, top: 0, width: 210, height: 297 });
    expect(placeOnPaper(279.4, 215.9).paper).toEqual([279.4, 215.9]);
    expect(placeOnPaper(254, 190.5)).toEqual({ paper: [297, 210], left: 21.5, top: 9.75, width: 254, height: 190.5 });
    const big = placeOnPaper(841, 594);
    expect(big.width).toBeCloseTo(297);
    expect(big.height).toBeLessThan(210);
  });
});

describe('글꼴이 없는 PC', () => {
  it('원래 글꼴을 먼저 두고 비슷한 앱 글꼴을 뒤에 붙인다', () => {
    expect(withBundledFont("'맑은 고딕',sans-serif")).toBe("'맑은 고딕',MyMemoSans,sans-serif");
    expect(withBundledFont('함초롬바탕')).toBe('함초롬바탕,MyMemoSerif,serif');
    expect(withBundledFont("'굴림체'")).toBe("'굴림체',MyMemoMono,monospace");
  });
  it('이모지 글꼴보다 앞에 둔다 (숫자가 이모지로 찍히지 않게)', () => {
    expect(withBundledFont("'바탕','Noto Color Emoji',serif")).toBe("'바탕',MyMemoSerif,'Noto Color Emoji',serif");
  });
});
