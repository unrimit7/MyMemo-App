// 휴대폰 엑셀 터치 점검: 편집기(톡·두 번 톡·밀기·모서리 점·길게 누르기·두 손가락), 크게 보기·메모 카드의 두 손가락 확대/축소
// 사용: node scripts/run_excel_touch_playwright.mjs [스크린샷 폴더]   (CHROME_PATH로 브라우저 지정 가능)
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
setTimeout(() => { console.error('[TIMEOUT] 100초 초과'); process.exit(1); }, 100000).unref();

async function sample(frozen) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('표', frozen ? { views: [{ state: 'frozen', xSplit: 1, ySplit: 2 }] } : {});
  for (let r = 1; r <= 120; r++) for (let c = 1; c <= 20; c++) ws.getCell(r, c).value = `r${r}c${c}`;
  if (!frozen) ws.mergeCells('C10:D11');
  return `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await wb.xlsx.writeBuffer()).toString('base64')}`;
}

let server;
let browser;
try {
  server = await createServer({ server: { port: 5196, strictPort: true }, logLevel: 'error' });
  await server.listen();
  browser = await chromium.launch({ executablePath: chrome, headless: true });
  const ctx = await browser.newContext({ viewport: { width: 390, height: 780 }, deviceScaleFactor: 2, isMobile: true, hasTouch: true });
  const page = await ctx.newPage();
  // 코드로 만든 이벤트의 offsetX/Y를 0으로 주는 휴대폰 브라우저 흉내 (톡 누르면 A1이 선택되던 문제)
  await page.addInitScript(() => {
    for (const key of ['offsetX', 'offsetY']) {
      const own = Object.getOwnPropertyDescriptor(MouseEvent.prototype, key);
      Object.defineProperty(MouseEvent.prototype, key, { configurable: true, get() { return this.isTrusted ? own.get.call(this) : 0; } });
    }
  });
  const errors = [];
  page.on('pageerror', (e) => errors.push(e.message));
  const cdp = await ctx.newCDPSession(page);
  const touch = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts.map(([x, y], id) => ({ x, y, id })) });
  const drag = async (from, to, { hold = 0, steps = 10, settle = 350 } = {}) => {
    const at = (i) => from.map(([x, y], k) => [x + ((to[k][0] - x) * i) / steps, y + ((to[k][1] - y) * i) / steps]);
    for (let n = 1; n <= from.length; n++) await touch('touchStart', from.slice(0, n));
    if (hold) await page.waitForTimeout(hold);
    for (let i = 1; i <= steps; i++) { await touch('touchMove', at(i)); await page.waitForTimeout(16); }
    await page.waitForTimeout(120); // 멈췄다 떼면 관성이 붙지 않는다
    await touch('touchEnd', []);
    await page.waitForTimeout(settle);
  };
  const tap = async (x, y) => { await touch('touchStart', [[x, y]]); await touch('touchEnd', []); };
  const shot = async (name) => {
    if (!shotDir) return;
    fs.mkdirSync(shotDir, { recursive: true });
    await page.screenshot({ path: path.join(shotDir, `${name}.png`) });
  };
  const state = () => page.evaluate(() => {
    const wb = window.__excelUniverAPI.getActiveWorkbook();
    const ws = wb.getActiveSheet();
    const s = ws.getScrollState();
    const input = document.getElementById('__editor___INTERNAL_EDITOR__DOCS_NORMAL');
    return {
      sel: wb.getActiveRange()?.getA1Notation(), zoom: ws.getZoom(), row: s.sheetViewStartRow, col: s.sheetViewStartColumn, s,
      editing: wb.isCellEditing(), keyboardOff: input?.getAttribute('inputmode') === 'none', focused: document.activeElement === input,
      dirty: document.body.innerText.includes('수정됨'),
    };
  });
  const box = () => page.evaluate(() => {
    const r = document.querySelector('canvas[id^="univer-sheet-main-canvas"]').getBoundingClientRect();
    return { x: r.x, y: r.y, w: r.width, h: r.height };
  });
  const dot = async (name) => {
    const b = await page.getByTestId(`excel-touch-handle-${name}`).boundingBox();
    return b && [b.x + b.width / 2, b.y + b.height / 2];
  };
  const openEditor = async (url, id) => {
    await page.evaluate(([u, i]) => window.__loadExcel(u, '표.xlsx', i), [url, id]);
    await page.waitForFunction(() => window.__excelIsReady?.(), null, { timeout: 30000 });
    await page.waitForTimeout(2200);
  };

  await page.goto('http://localhost:5196/viewer_test.html');
  await page.waitForFunction(() => window.__loadExcel, null, { timeout: 40000 });
  await openEditor(await sample(false), 'touch1');
  const c = await box();
  assert(c.x <= 1 && c.w >= 388, `편집기 표가 휴대폰 폭을 꽉 채움 (${c.w}px)`);
  // 기본 칸 88x20, 머리글 46x26
  const cell = (row, col) => [c.x + 46 + 88 * col + 44, c.y + 26 + 20 * row + 10];

  await tap(...cell(4, 1));
  await page.waitForTimeout(500);
  let s = await state();
  assert(s.sel === 'B5' && !s.editing, `톡 누르면 셀 선택 (${s.sel})`);
  assert(s.keyboardOff, '셀을 고르기만 할 때는 화면 키보드를 띄우지 않음');
  await shot('1_선택');

  await tap(...cell(10, 3)); // 병합 칸(C10:D11)의 오른쪽 아래
  await page.waitForTimeout(400);
  s = await state();
  assert(s.sel === 'C10:D11', `병합 칸을 톡 누르면 병합 전체 선택 (${s.sel})`);

  // 한 손가락으로 살짝 떨려도 선택, 밀면 이동
  await drag([cell(6, 2)], [[cell(6, 2)[0] + 6, cell(6, 2)[1] + 4]], { steps: 2 });
  s = await state();
  assert(s.sel === 'C7', `손가락이 조금 떨려도 셀 하나만 선택 (${s.sel})`);
  await drag([cell(18, 1)], [[cell(18, 1)[0], cell(18, 1)[1] - 200]]);
  s = await state();
  assert(s.sel === 'C7' && s.row >= 9 && s.row <= 10, `한 손가락으로 밀면 화면 이동, 선택은 그대로 (맨 위 ${s.row + 1}행)`);
  await drag([cell(3, 1)], [[cell(3, 1)[0], cell(3, 1)[1] + 380]]);
  assert((await state()).row === 0, '맨 위를 넘겨 밀어도 첫 행에서 멈춤');
  await drag([cell(18, 1)], [[cell(18, 1)[0], cell(18, 1)[1] - 100]]);
  assert((await state()).row >= 4, '끝까지 민 뒤 반대로 밀면 바로 움직임');
  await drag([cell(3, 1)], [[cell(3, 1)[0], cell(3, 1)[1] + 380]]);

  // 모서리 점
  await tap(...cell(4, 1));
  await page.waitForTimeout(500);
  await drag([await dot('end')], [cell(7, 1)]);
  s = await state();
  assert(s.sel === 'B5:B8' && !s.dirty, `끝 점을 끌면 범위가 늘어나고 내용은 안 바뀜 (${s.sel})`);
  await shot('2_범위');
  await drag([await dot('end')], [cell(9, 2)]);
  s = await state();
  assert(s.sel === 'B5:D11', `${s.sel} 병합 칸이 걸리면 병합 전체가 선택됨`);
  await drag([await dot('start')], [cell(2, 0)]);
  s = await state();
  assert(s.sel === 'A3:D11', `시작 점을 끌면 위·왼쪽으로 늘어남 (${s.sel})`);
  await drag([cell(13, 0)], [cell(16, 1)], { hold: 550 });
  s = await state();
  assert(s.sel === 'A14:B17', `길게 누른 뒤 끌면 새 범위 선택 (${s.sel})`);

  // 두 손가락
  const mid = [c.x + c.w / 2, c.y + c.h / 2];
  const pair = (gap, dx = 0, dy = 0) => [[mid[0] - gap + dx, mid[1] + dy], [mid[0] + gap + dx, mid[1] + dy]];
  await drag(pair(40), pair(80));
  s = await state();
  assert(Math.abs(s.zoom - 2) < 0.1 && s.sel === 'A14:B17', `두 손가락을 벌리면 확대 (${Math.round(s.zoom * 100)}%)`);
  await shot('3_확대');
  await drag(pair(150), pair(30));
  s = await state();
  assert(Math.abs(s.zoom - 0.4) < 0.05, `좁히면 100% 아래로도 축소 (${Math.round(s.zoom * 100)}%)`);
  await shot('4_축소');
  await drag(pair(150), pair(15));
  assert(Math.abs((await state()).zoom - 0.2) < 0.01, '가장 작은 배율은 20%');
  await drag(pair(20), pair(100));
  const z = (await state()).zoom;
  await drag(pair(60, 0, 100), pair(60, 0, -100));
  s = await state();
  assert(Math.abs(s.zoom - z) < 0.02 && s.row >= 8, `두 손가락을 같이 밀면 이동만 (맨 위 ${s.row + 1}행)`);
  assert(!s.dirty, '이동·확대만 해서는 수정됨이 아님');

  // 두 번 톡 → 입력
  await tap(...mid);
  await page.waitForTimeout(120);
  await tap(...mid);
  await page.waitForTimeout(600);
  s = await state();
  assert(s.editing && !s.keyboardOff && s.focused, '두 번 톡 누르면 입력 시작, 화면 키보드 허용');
  await page.keyboard.type('X');
  await tap(mid[0], mid[1] + 60);
  await page.waitForTimeout(900);
  s = await state();
  assert(!s.editing && s.dirty && s.keyboardOff, '다른 셀을 누르면 입력이 확정되고 키보드 내려감');

  // 틀 고정
  await openEditor(await sample(true), 'touch2');
  await drag([cell(18, 2)], [[cell(18, 2)[0], cell(18, 2)[1] - 200]]);
  await tap(...cell(5, 1));
  await page.waitForTimeout(500);
  s = await state();
  assert(/^B1[56]$/.test(s.sel), `틀 고정 시트도 밀어서 이동 후 보이는 칸 선택 (${s.sel})`);
  const d = await dot('end');
  assert(d && Math.abs(d[1] - (c.y + 26 + 120)) < 22, '틀 고정 시트에서도 점이 선택 칸 모서리에 있음');
  await drag([d], [cell(8, 2)]);
  const endRow = Number(s.sel.slice(1)) + 3;
  assert((await state()).sel === `${s.sel}:C${endRow}`, `틀 고정 시트 범위 늘리기 (${(await state()).sel})`);
  await shot('5_틀고정');

  // 크게 보기
  const url = await sample(false);
  await page.evaluate((u) => window.__loadExcelViewer(u, '표.xlsx', 'touch3'), url);
  await page.waitForSelector('.excel-filler');
  await page.waitForTimeout(600);
  const view = (sel) => page.evaluate((q) => {
    const el = document.querySelector(q).closest('.inline-block');
    return { zoom: Number(el.style.zoom) || 1, top: el.parentElement.scrollTop, left: el.parentElement.scrollLeft };
  }, sel);
  const under = () => page.evaluate(([x, y]) => document.elementFromPoint(x, y)?.closest('td')?.innerText, mid);
  const held = await under();
  await drag(pair(40), pair(80));
  let v = await view('table');
  assert(Math.abs(v.zoom - 2) < 0.1, `크게 보기: 벌리면 확대 (${Math.round(v.zoom * 100)}%)`);
  assert((await under()) === held, `크게 보기: 손가락 가운데 칸이 그대로 있음 (${held})`);
  await drag(pair(150), pair(30));
  v = await view('table');
  assert(Math.abs(v.zoom - 0.4) < 0.05, `크게 보기: 좁히면 축소 (${Math.round(v.zoom * 100)}%)`);
  await shot('6_크게보기_축소');

  // 메모 카드
  await page.evaluate((u) => window.__loadInlineCard(u, '표.xlsx', 'touch4'), url);
  await page.waitForSelector('.excel-inline-viewer .excel-filler', { state: 'attached' });
  await page.waitForTimeout(800);
  const g = await page.locator('.excel-inline-grid').boundingBox();
  const y = Math.min(700, g.y + 150);
  const mx = g.x + g.width / 2;
  await drag([[mx - 120, y], [mx + 120, y]], [[mx - 60, y], [mx + 60, y]]);
  v = await view('.excel-inline-viewer table');
  assert(Math.abs(v.zoom - 0.5) < 0.06, `메모 카드: 좁히면 축소 (${Math.round(v.zoom * 100)}%)`);
  await shot('7_카드');
  assert(errors.length === 0, `페이지 오류 없음 ${errors.join(' / ')}`);
  console.log('모두 통과');
} catch (e) {
  console.error(e);
  process.exitCode = 1;
} finally {
  await browser?.close();
  await server?.close();
}
