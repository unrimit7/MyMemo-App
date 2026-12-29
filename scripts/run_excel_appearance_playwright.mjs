// 엑셀 모양 점검: 한셀 양식(기본 열 너비·행 높이, 격자선 숨김, 로고 그림)이 편집기·카드·큰 화면에서 같은 비율로 보이는지,
// 그림을 끌어 옮기면 '수정됨'이 되고 저장 파일에 새 위치가 들어가는지 확인한다.
// 사용: node scripts/run_excel_appearance_playwright.mjs [샘플.xlsx] [스크린샷 폴더]   (CHROME_PATH로 브라우저 지정 가능)
import { chromium } from 'playwright-core';
import { createServer } from 'vite';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import fs from 'fs';
import path from 'path';

const [, , sample, shotDir] = process.argv;
const chrome = process.env.CHROME_PATH || 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe';
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const assert = (ok, msg) => {
  if (!ok) throw new Error(`[AssertionFailed] ${msg}`);
  console.log('  통과:', msg);
};
setTimeout(() => { console.error('[TIMEOUT] 90초 초과'); process.exit(1); }, 90000).unref();

async function makeForm() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('양식', { properties: { defaultColWidth: 4.375, defaultRowHeight: 30 }, views: [{ showGridLines: false }] });
  ws.getCell('A1').value = '신청서';
  ws.mergeCells('A1:H2');
  ws.getCell('H10').value = '끝';
  ws.addImage(wb.addImage({ base64: PNG, extension: 'png' }), {
    tl: { nativeCol: 2, nativeColOff: 0, nativeRow: 4, nativeRowOff: 0 },
    br: { nativeCol: 5, nativeColOff: 0, nativeRow: 6, nativeRowOff: 0 },
    editAs: 'oneCell',
  });
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const styles = await zip.file('xl/styles.xml').async('string');
  zip.file('xl/styles.xml', styles.replace('<name val="Calibri"/>', '<name val="나눔고딕"/>'));
  return zip.generateAsync({ type: 'nodebuffer' });
}

let server;
let browser;
try {
  const bytes = sample ? fs.readFileSync(sample) : await makeForm();
  const url = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${bytes.toString('base64')}`;
  server = await createServer({ server: { port: 5197, strictPort: true }, logLevel: 'error' });
  await server.listen();
  browser = await chromium.launch({ executablePath: chrome, headless: true });
  const page = await browser.newPage({ viewport: { width: 1280, height: 1200 } });
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push(e.message));
  const shot = async (name) => {
    if (!shotDir) return;
    fs.mkdirSync(shotDir, { recursive: true });
    await page.screenshot({ path: path.join(shotDir, `${name}.png`) });
  };
  await page.goto('http://localhost:5197/viewer_test.html');
  await page.waitForFunction(() => window.__loadExcel, null, { timeout: 40000 });

  await page.evaluate((u) => window.__loadExcel(u, '양식.xlsx', 'look1'), url);
  await page.waitForFunction(() => window.__excelIsReady?.(), null, { timeout: 20000 });
  await page.waitForTimeout(2500);
  await shot('editor');
  const read = () => page.evaluate(() => {
    const s = window.__excelUniverAPI.getActiveWorkbook().save();
    const sh = s.sheets[s.sheetOrder[0]];
    const d = JSON.parse(s.resources.find((r) => r.name === 'SHEET_DRAWING_PLUGIN').data)[sh.id].data;
    const p = Object.values(d)[0];
    return { w: sh.defaultColumnWidth, h: sh.defaultRowHeight, grid: sh.showGridlines, zoom: sh.zoomRatio, t: p.transform, from: p.sheetTransform.from };
  });
  const before = await read();
  assert(before.w === 35 && before.h === 40 && before.grid === 0, '편집기 기본 열 35px, 행 40px, 격자선 숨김');
  const dirty = () => page.evaluate(() => document.body.innerText.includes('수정됨'));
  assert(!(await dirty()), '열기만 했을 때는 수정됨이 아님');

  // 그림을 화면에서 끌어 오른쪽으로 옮긴다
  const canvas = await page.evaluate(() => {
    const c = [...document.querySelectorAll('canvas')].sort((a, b) => b.width * b.height - a.width * a.height)[0].getBoundingClientRect();
    return { x: c.x, y: c.y };
  });
  const cx = canvas.x + (46 + before.t.left + before.t.width / 2) * before.zoom;
  const cy = canvas.y + (26 + before.t.top + before.t.height / 2) * before.zoom;
  await page.mouse.move(cx, cy);
  await page.mouse.down();
  await page.mouse.move(cx + 40, cy, { steps: 6 });
  await page.mouse.move(cx + 80, cy, { steps: 6 });
  await page.mouse.up();
  await page.waitForTimeout(1200);
  await shot('editor_moved');
  const after = await read();
  assert(after.t.left > before.t.left + 40, `그림이 옮겨짐 (${before.t.left} → ${after.t.left}px)`);
  assert(await dirty(), '그림을 옮기면 수정됨으로 표시');
  await page.evaluate(() => window.__excelModalExecuteSave());
  await page.waitForFunction(() => window.__SAVED_EXCEL__, null, { timeout: 10000 });
  const saved = new ExcelJS.Workbook();
  await saved.xlsx.load(Buffer.from((await page.evaluate(() => window.__SAVED_EXCEL__)).split(',')[1], 'base64'));
  const image = saved.worksheets[0].getImages()[0];
  assert(image?.range.tl.nativeCol === after.from.column, '저장 파일의 그림도 새 위치');

  // Enter를 누르지 않고 바로 저장 버튼을 눌러도 입력 중이던 내용이 저장된다 (그림이 있어도 경고 창 없이)
  for (const how of ['저장 버튼', 'Ctrl+S']) {
    await page.evaluate((u) => { window.__SAVED_EXCEL__ = undefined; return window.__loadExcel(u, '양식.xlsx', 'look4'); }, url);
    await page.waitForFunction(() => window.__excelIsReady?.(), null, { timeout: 20000 });
    await page.waitForTimeout(2000);
    const text = `입력 중 ${how}`;
    await page.mouse.click(canvas.x + (46 + 35 * 3) * before.zoom, canvas.y + (26 + 30) * before.zoom);
    await page.waitForTimeout(300);
    await page.keyboard.press('F2');
    await page.waitForTimeout(500);
    await page.keyboard.press('Control+A');
    await page.keyboard.type(text);
    await page.waitForTimeout(300);
    if (how === 'Ctrl+S') await page.keyboard.press('Control+s');
    else await page.getByText('저장 및 반영').click();
    await page.waitForFunction(() => window.__SAVED_EXCEL__, null, { timeout: 8000 });
    const typed = new ExcelJS.Workbook();
    await typed.xlsx.load(Buffer.from((await page.evaluate(() => window.__SAVED_EXCEL__)).split(',')[1], 'base64'));
    assert(typed.worksheets[0].getCell('A1').value === text, `Enter 없이 ${how}: 입력한 내용이 저장됨`);
    assert(typed.worksheets[0].getImages().length === 1, `Enter 없이 ${how}: 그림도 남아 있음`);
  }

  await page.evaluate((u) => window.__loadExcelViewer(u, '양식.xlsx', 'look2'), url);
  await page.waitForSelector('.excel-filler');
  await page.waitForTimeout(300);
  await shot('viewer');
  const thWidth = (sel) => page.evaluate((s) => document.querySelectorAll(s)[2].getBoundingClientRect().width, sel);
  assert(Math.abs((await thWidth('thead th')) - 35) <= 1, '큰 화면 보기 열 너비 35px');

  await page.evaluate((u) => window.__loadInlineCard(u, '양식.xlsx', 'look3'), url);
  await page.waitForSelector('.excel-inline-viewer .excel-filler', { state: 'attached' });
  await page.waitForTimeout(300);
  await shot('card');
  assert(Math.abs((await thWidth('.excel-inline-viewer thead th')) - 35) <= 1, '메모 카드 열 너비 35px');
  assert((await page.locator('.excel-inline-viewer td img').count()) === 1, '메모 카드에 그림 표시');
  assert(pageErrors.length === 0, `페이지 오류 없음 ${pageErrors.join(' / ')}`);
  console.log('모두 통과');
} catch (e) {
  console.error(e);
  process.exitCode = 1;
} finally {
  await browser?.close();
  await server?.close();
}
