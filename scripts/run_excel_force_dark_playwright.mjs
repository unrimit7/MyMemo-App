// 휴대폰 브라우저의 '어둡게 보기' 강제 적용 점검: 엑셀 편집기 표·수식줄·칸 입력기, 크게 보기, 메모 카드에서 글자 뒤가 밝은지 화면 픽셀로 확인한다
// 사용: node scripts/run_excel_force_dark_playwright.mjs [스크린샷 폴더]   (CHROME_PATH로 브라우저 지정 가능)
import { chromium } from 'playwright-core';
import { createServer } from 'vite';
import ExcelJS from 'exceljs';
import fs from 'fs';
import path from 'path';

const [, , shotDir] = process.argv;
const chrome = process.env.CHROME_PATH || 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe';
const assert = (ok, msg) => {
  if (!ok) throw new Error(`[AssertionFailed] ${msg}`);
  console.log('  통과:', msg);
};
setTimeout(() => { console.error('[TIMEOUT] 80초 초과'); process.exit(1); }, 80000).unref();

let server;
let browser;
try {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('표');
  ws.getCell('A1').value = '바탕';
  ws.getCell('B5').value = '노란 칸';
  ws.getCell('B5').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  const url = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await wb.xlsx.writeBuffer()).toString('base64')}`;
  server = await createServer({ server: { port: 5195, strictPort: true }, logLevel: 'silent' });
  await server.listen();
  browser = await chromium.launch({ executablePath: chrome, headless: true, args: ['--blink-settings=forceDarkModeEnabled=true'] });

  const check = async (label, ignoreOptOut) => {
    const page = await (await browser.newContext({ viewport: { width: 390, height: 780 }, isMobile: true, hasTouch: true })).newPage();
    if (ignoreOptOut) await page.addInitScript(() => { window.__forceTableCanvas = true; });
    await page.goto('http://localhost:5195/viewer_test.html');
    await page.waitForFunction(() => window.__loadExcel, null, { timeout: 40000 });
    // 삼성 인터넷처럼 'only light' 요청을 무시하는 브라우저 흉내
    if (ignoreOptOut) await page.addStyleTag({ content: '* { color-scheme: light !important; }' });
    await page.evaluate((u) => window.__loadExcel(u, '표.xlsx', 'dark1'), url);
    await page.waitForFunction(() => window.__excelIsReady?.(), null, { timeout: 30000 });
    await page.waitForTimeout(2000);
    const at = async (points) => {
      const png = (await page.screenshot(shotDir ? { path: path.join(shotDir, `어둡게_${ignoreOptOut ? '무시' : '기본'}.png`) } : {})).toString('base64');
      return page.evaluate(async ([b64, pts]) => {
        const img = new Image();
        img.src = `data:image/png;base64,${b64}`;
        await img.decode();
        const c = document.createElement('canvas');
        c.width = img.width; c.height = img.height;
        const g = c.getContext('2d');
        g.drawImage(img, 0, 0);
        return pts.map(([x, y]) => [...g.getImageData(x, y, 1, 1).data].slice(0, 3));
      }, [png, points]);
    };
    const box = await page.locator('canvas[id^="univer-sheet-main-canvas"]').boundingBox();
    const bar = await page.locator('canvas[id="univer-doc-main-canvas"]').first().boundingBox();
    const [empty, formula] = await at([[box.x + 200, box.y + 200], [bar.x + bar.width - 6, bar.y + bar.height / 2]]);
    const white = (p) => p.every((v) => v > 240);
    assert(white(empty), `${label}: 표 바탕이 흰색 (${empty})`);
    assert(white(formula), `${label}: 수식줄 바탕이 흰색 (${formula})`);
    const cell = [box.x + 46 + 88 * 2 - 10, box.y + 26 + 20 * 4 + 10];
    for (let i = 0; i < 2; i++) { await page.touchscreen.tap(...cell); await page.waitForTimeout(100); }
    await page.waitForTimeout(700);
    assert(await page.evaluate(() => window.__excelUniverAPI.getActiveWorkbook().isCellEditing()), `${label}: 두 번 톡 눌러 입력 시작`);
    const [fill] = await at([cell]);
    assert(fill[0] > 240 && fill[1] > 240 && fill[2] < 60, `${label}: 입력 중에도 칸 채우기 색 유지 (${fill})`);
    // 크게 보기와 메모 카드: B3(빈 칸)은 흰색, B5는 노란색
    for (const [name, load, root] of [['크게 보기', '__loadExcelViewer', ''], ['메모 카드', '__loadInlineCard', '.excel-inline-viewer ']]) {
      await page.evaluate(([u, fn]) => window[fn](u, '표.xlsx', 'dark2'), [url, load]);
      await page.waitForSelector(`${root}.excel-filler`, { state: 'attached' });
      await page.waitForTimeout(900);
      const spot = (row, col) => page.evaluate(([q, rr, cc]) => {
        const t = [...document.querySelectorAll(`${q}table`)].find((x) => x.querySelector('.excel-filler'));
        const b = t.tBodies[0].rows[rr].cells[cc].getBoundingClientRect();
        return [Math.round(b.right - 8), Math.round(b.top + b.height / 2)];
      }, [root, row, col]);
      const [blank, yellow] = await at([await spot(2, 2), await spot(4, 2)]);
      assert(white(blank), `${label}: ${name} 바탕이 흰색 (${blank})`);
      assert(yellow[0] > 240 && yellow[1] > 240 && yellow[2] < 60, `${label}: ${name} 칸 채우기 색 유지 (${yellow})`);
    }
    await page.context().close();
  };
  if (shotDir) fs.mkdirSync(shotDir, { recursive: true });
  await check('크롬 어둡게 보기', false);
  await check("'밝게 유지' 요청을 무시하는 브라우저", true);
  console.log('모두 통과');
} catch (e) {
  console.error(e);
  process.exitCode = 1;
} finally {
  await browser?.close();
  await server?.close();
}
