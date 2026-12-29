// 첨부 문서만 인쇄 점검: 카드·큰 화면·편집기의 [인쇄]가 메모 없이 그 파일만, 저장하지 않은 수정까지 담아 인쇄 창으로 보내는지 확인한다.
// 사용: node scripts/run_print_attachment_playwright.mjs [결과 PDF 폴더] [추가로 인쇄해 볼 엑셀 ...]   (CHROME_PATH로 브라우저 지정 가능)
import { chromium } from 'playwright-core';
import { createServer } from 'vite';
import ExcelJS from 'exceljs';
import fs from 'fs';
import path from 'path';
import { PDFDocument, StandardFonts } from 'pdf-lib';

const [, , outDir, ...extra] = process.argv;
const chrome = process.env.CHROME_PATH || 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe';
const REAL = 'docs/office-upgrade/samples/real';
const PORT = 5198;
const assert = (ok, msg) => {
  if (!ok) throw new Error(`[AssertionFailed] ${msg}`);
  console.log('  통과:', msg);
};
setTimeout(() => { console.error('[TIMEOUT] 110초 초과'); process.exit(1); }, 110000).unref();

const XLSX = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,';
const HWP = 'data:application/x-hwp;base64,';

async function makeBook() {
  const wb = new ExcelJS.Workbook();
  const a = wb.addWorksheet('가로표', { pageSetup: { paperSize: 9, orientation: 'landscape', horizontalCentered: true, printTitlesRow: '1:1' } });
  a.addRow(['번호', '이름', '비고']);
  for (let i = 1; i <= 80; i++) a.addRow([i, `항목 ${i}`, '확인']);
  a.headerFooter.oddFooter = '&C&P / &N';
  const b = wb.addWorksheet('둘째');
  b.getCell('B2').value = '둘째 시트 내용';
  return XLSX + Buffer.from(await wb.xlsx.writeBuffer()).toString('base64');
}

let server;
let browser;
try {
  server = await createServer({ server: { port: PORT, strictPort: true }, logLevel: 'error' });
  await server.listen();
  browser = await chromium.launch({ executablePath: chrome, headless: true });
  const context = await browser.newContext({ viewport: { width: 1280, height: 900 } });
  // 인쇄 창 대신, 인쇄로 넘어간 문서를 모아 둔다
  await context.addInitScript(() => {
    window.print = () => {
      const pages = [...document.querySelectorAll('.page')];
      (window.top.__printed ||= []).push({
        html: document.documentElement.outerHTML,
        title: document.title,
        text: document.body.textContent,
        pages: pages.length,
        photos: [...document.images].map((i) => i.naturalWidth),
        // PDF 쪽 그림: 빨간 점(시험용 주석)과 글자(검은 점)가 실제로 그려졌는지 센다
        inks: [...document.images].filter((i) => i.src.startsWith('blob:')).map((i) => {
          const c = document.createElement('canvas');
          c.width = i.naturalWidth; c.height = i.naturalHeight;
          const x = c.getContext('2d');
          x.drawImage(i, 0, 0);
          const d = x.getImageData(0, 0, c.width, c.height).data;
          let red = 0; let dark = 0;
          for (let k = 0; k < d.length; k += 4) { if (d[k] > 180 && d[k + 1] < 90 && d[k + 2] < 90) red++; else if (d[k] < 90 && d[k + 1] < 90 && d[k + 2] < 90) dark++; }
          return { w: c.width, h: c.height, red, dark };
        }),
        sizes: pages.map((p) => [Math.round(p.offsetWidth), Math.round(p.offsetHeight)]),
        fonts: [...document.fonts].filter((f) => f.status === 'loaded').map((f) => `${f.family} ${f.weight}`),
      });
    };
  });
  const page = await context.newPage();
  const errors = [];
  const outside = [];
  page.on('request', (r) => { if (/^(https?|wss?):/.test(r.url()) && new URL(r.url()).hostname !== 'localhost') outside.push(r.url()); });
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('dialog', (d) => { console.log('  안내 창:', d.message()); d.accept(); });
  await page.goto(`http://localhost:${PORT}/viewer_test.html`);
  await page.waitForFunction(() => window.__loadExcel, null, { timeout: 40000 });

  let shots = 0;
  const printed = async (name, act) => {
    await page.evaluate(() => { window.__printed = []; });
    await act();
    await page.waitForFunction(() => window.__printed.length > 0, null, { timeout: 25000 });
    const job = await page.evaluate(() => window.__printed[0]);
    if (outDir) {
      fs.mkdirSync(outDir, { recursive: true });
      const p = await context.newPage();
      await p.goto(`http://localhost:${PORT}/rhwp/print.html`);
      await p.setContent(job.html);
      await p.evaluate(() => document.fonts.ready);
      await p.pdf({ path: path.join(outDir, `${++shots}_${name}.pdf`), preferCSSPageSize: true, printBackground: true });
      await p.close();
    }
    return job;
  };
  const clickPrint = () => page.locator('button', { hasText: /^(🖨️ )?인쇄$/ }).first().click();
  const book = await makeBook();

  console.log('엑셀 큰 화면');
  await page.evaluate((u) => window.__loadExcelViewer(u, '표.xlsx', 'p1'), book);
  await page.getByText('항목 5', { exact: true }).waitFor();
  await page.waitForTimeout(500);
  let job = await printed('엑셀_가로표', clickPrint);
  assert(job.sizes.every(([w, h]) => w === 1123 && h === 794), 'A4 가로로 인쇄');
  assert(job.pages === 3 && job.text.includes(`3 / 3`), `여러 쪽으로 나뉘고 쪽 번호가 나옴 (${job.pages}쪽)`);
  assert(job.text.split('번호').length - 1 === job.pages, '반복할 제목 행이 쪽마다 나옴');
  assert(!job.text.includes('둘째 시트 내용') && job.title === '표', '보고 있는 시트만, 파일 이름으로');
  await page.getByRole('button', { name: '둘째', exact: true }).last().click();
  job = await printed('엑셀_둘째', () => page.keyboard.press('Control+p'));
  assert(job.text.includes('둘째 시트 내용') && !job.text.includes('항목 1'), 'Ctrl+P는 지금 시트를 인쇄');

  console.log('좌우 여백이 다른 파일');
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('양식', { pageSetup: { paperSize: 9, horizontalCentered: true, margins: { left: 1.16, right: 0.4, top: 0.4, bottom: 0.4, header: 0.3, footer: 0.3 } } });
  ws.getColumn(1).width = 60;
  ws.getCell('A1').value = '치우친 양식';
  ws.getCell('A1').border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
  const uneven = XLSX + Buffer.from(await wb.xlsx.writeBuffer()).toString('base64');
  await page.evaluate((u) => window.__loadExcelViewer(u, '양식.xlsx', 'p6'), uneven);
  await page.getByText('치우친 양식').first().waitFor();
  await page.waitForTimeout(500);
  const sides = (j) => { const m = j.html.match(/class="view" style="left:([\d.]+)px;top:[\d.]+px;width:([\d.]+)px[^"]*scale\(([\d.]+)\)/); return [+m[1], 793.7 - m[1] - m[2] * m[3]]; };
  await clickPrint();
  await page.locator('#mymemo-print-margin').waitFor();
  if (outDir) { fs.mkdirSync(outDir, { recursive: true }); await page.screenshot({ path: path.join(outDir, '여백_고르기.png') }); }
  await page.keyboard.press('Escape');
  await page.locator('#mymemo-print-margin').waitFor({ state: 'detached' });
  assert(await page.getByText('치우친 양식').first().isVisible(), 'Esc는 여백 창만 닫고 문서는 그대로');
  job = await printed('여백_가운데', async () => { await clickPrint(); await page.getByText('종이 가운데로').click(); });
  assert(Math.abs(sides(job)[0] - sides(job)[1]) < 1, `가운데로 고르면 좌우가 같음 (${sides(job).map(Math.round)}px)`);
  job = await printed('여백_파일', async () => { await clickPrint(); await page.getByText('파일 여백 그대로').click(); });
  assert(sides(job)[0] - sides(job)[1] > 60, `파일 여백을 고르면 저장된 여백대로 (${sides(job).map(Math.round)}px)`);

  job = await printed('여백_기본', async () => { await clickPrint(); await page.locator('#mymemo-print-margin').waitFor(); await page.keyboard.press('Enter'); });
  assert(Math.abs(sides(job)[0] - sides(job)[1]) < 1, 'Enter만 누르면 항상 종이 가운데로 (직전에 파일 여백을 골랐어도)');

  console.log('메모 카드');
  await page.evaluate((u) => window.__loadInlineCard(u, '표.xlsx', 'att-p2'), book);
  await page.locator('.excel-btn-print').waitFor();
  await page.waitForTimeout(800);
  job = await printed('카드', () => page.locator('.excel-btn-print').click());
  assert(job.text.includes('항목 80') && !job.text.includes('메모 하단 내용'), '메모 글 없이 첨부 전체 행이 인쇄됨');
  await page.locator('.excel-sheet-pill', { hasText: '둘째' }).click();
  await page.waitForTimeout(600);
  job = await printed('카드_둘째', () => page.locator('.excel-btn-print').click());
  assert(job.text.includes('둘째 시트 내용'), '카드에서 고른 시트를 인쇄');

  console.log('엑셀 편집기');
  await page.evaluate((u) => window.__loadExcel(u, '표.xlsx', 'p3'), book);
  await page.waitForFunction(() => window.__excelIsReady?.(), null, { timeout: 25000 });
  await page.waitForTimeout(1500);
  await page.evaluate(() => { window.__SAVED_EXCEL__ = undefined; window.__excelUniverAPI.getActiveWorkbook().getActiveSheet().getRange('B2').setValue('방금 고친 값'); });
  job = await printed('편집기_엑셀', clickPrint);
  assert(job.text.includes('방금 고친 값'), '저장하지 않은 수정 내용이 인쇄됨');
  assert(!(await page.evaluate(() => window.__SAVED_EXCEL__)), '인쇄만으로 저장되지는 않음');

  console.log('수식이 있는 표');
  const form = XLSX + fs.readFileSync(path.join(REAL, '실파일A_인사평가_한셀.xlsx')).toString('base64');
  await page.evaluate((u) => { window.__excelIsReady = undefined; return window.__loadExcel(u, '인사평가.xlsx', 'p5'); }, form);
  await page.waitForFunction(() => window.__excelIsReady?.(), null, { timeout: 25000 });
  await page.waitForTimeout(1500);
  await page.evaluate(() => { window.__excelUniverAPI.getActiveWorkbook().getActiveSheet().getRange('F4').setValue(50); });
  await page.waitForTimeout(1000);
  job = await printed('편집기_수식', clickPrint);
  assert(!job.text.includes('IF(') && job.text.includes('13,500,000원'), '값을 고치면 합계도 다시 계산되어 인쇄됨 (수식 글자가 그대로 나오지 않음)');

  for (const file of ['한글C_업무계획_한글.hwp', '한글C_업무계획_한글.hwpx']) {
    console.log(file);
    const url = HWP + fs.readFileSync(path.join(REAL, file)).toString('base64');
    await page.evaluate(([u, n]) => window.__loadHwp(u, n, 'viewer', n), [url, file]);
    await page.locator('button', { hasText: /^인쇄$/ }).and(page.locator(':enabled')).waitFor({ timeout: 25000 });
    job = await printed(`보기_${file}`, clickPrint);
    assert(JSON.stringify(job.sizes) === '[[794,1123],[794,1123],[1123,794]]', `한글 3쪽이 A4 그대로, 가로 쪽은 가로로 (${JSON.stringify(job.sizes)})`);
    if (file.endsWith('x')) continue;
    await page.evaluate(([u, n]) => { window.__hwpIsReady = false; return window.__loadHwp(u, n, 'editor', n); }, [url, file]);
    await page.waitForFunction(() => window.__hwpIsReady, null, { timeout: 30000 });
    await page.waitForTimeout(1000);
    await page.evaluate(async () => {
      const f = document.querySelector('iframe');
      const auto = f.contentWindow.rhwpStudio.automation;
      await auto.execute('edit:find-replace', {}, { allowDialog: true });
      const d = f.contentDocument;
      const [a, b] = d.querySelectorAll('.find-dialog input[type="text"]');
      a.value = '업무'; a.dispatchEvent(new Event('input', { bubbles: true }));
      b.value = '출력'; b.dispatchEvent(new Event('input', { bubbles: true }));
      const btns = [...d.querySelectorAll('.find-dialog button')];
      btns.find((x) => x.textContent.trim() === '모두 바꾸기').click();
      await new Promise((r) => setTimeout(r, 400));
      btns.find((x) => x.textContent.trim() === '×')?.click();
    });
    job = await printed('편집기_한글', clickPrint);
    const squeezed = job.text.replace(/\s/g, '');
    assert(squeezed.includes('출력') && !squeezed.includes('업무'), '한글 편집기의 저장하지 않은 수정 내용이 인쇄됨');
    const frame = page.frameLocator('iframe').first();
    await frame.locator('#scroll-container').click({ position: { x: 300, y: 200 } });
    job = await printed('편집기_한글_CtrlP', () => page.keyboard.press('Control+p'));
    assert(job.pages === 3, '한글 편집기 안에서 Ctrl+P도 같은 인쇄');
  }

  console.log('PDF');
  const pdfDoc = await PDFDocument.create();
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
  for (const size of [[595.28, 841.89], [841.89, 595.28], [720, 540]]) pdfDoc.addPage(size).drawText('PRINT TEST', { x: 60, y: 400, size: 40, font });
  const pdf = `data:application/pdf;base64,${Buffer.from(await pdfDoc.save()).toString('base64')}`;
  const A4 = '[[794,1123],[1123,794],[1123,794]]';
  await page.evaluate((u) => window.__loadPdf(u, '문서.pdf', 'viewer'), pdf);
  await page.locator('button', { hasText: /^인쇄$/ }).and(page.locator(':enabled')).waitFor({ timeout: 20000 });
  job = await printed('PDF_보기', clickPrint);
  assert(JSON.stringify(job.sizes) === A4 && job.title === '문서', `세로·가로·발표 자료 쪽이 A4로 (${JSON.stringify(job.sizes)})`);
  assert(job.inks.length === 3 && job.inks.every((i) => i.dark > 500), `모든 쪽에 글자가 그려짐 (${job.inks.map((i) => `${i.w}x${i.h}`).join(', ')})`);
  // 실제로는 인쇄 창이 닫히면 앱이 인쇄용 프레임을 치우고 초점이 돌아온다
  await page.evaluate(() => document.getElementById('mymemo-print-frame')?.remove());
  job = await printed('PDF_CtrlP', () => page.keyboard.press('Control+p'));
  assert(job.pages === 3, 'PDF 보기에서 Ctrl+P도 같은 인쇄');
  await page.evaluate((u) => { window.__SAVED_PDF__ = undefined; return window.__loadPdf(u, '문서.pdf', 'editor'); }, pdf);
  await page.locator('button', { hasText: /^인쇄$/ }).and(page.locator(':enabled')).waitFor({ timeout: 20000 });
  await page.waitForTimeout(1200);
  await page.locator('button[title^="펜 드로잉"]').first().click();
  const spot = await page.evaluate(() => { const r = [...document.querySelectorAll('canvas')].sort((a, b) => b.width * b.height - a.width * a.height)[0].getBoundingClientRect(); return { x: r.x, y: r.y, w: r.width }; });
  await page.mouse.move(spot.x + spot.w * 0.3, 420);
  await page.mouse.down();
  await page.mouse.move(spot.x + spot.w * 0.7, 520, { steps: 8 });
  await page.mouse.up();
  await page.waitForTimeout(300);
  const before = job.inks[0];
  job = await printed('PDF_편집기', clickPrint);
  if (outDir) await page.screenshot({ path: path.join(outDir, 'PDF_편집기.png') });
  assert(job.inks[0].red + job.inks[0].dark > before.red + before.dark + 500, '저장하지 않은 펜 주석이 인쇄됨');
  assert(!(await page.evaluate(() => window.__SAVED_PDF__)), 'PDF도 인쇄만으로 저장되지는 않음');
  assert(await page.evaluate((u) => {
    const div = document.createElement('div');
    div.innerHTML = window.__renderAttachmentsInHtml('<a href="attachment:att-z1">문서.pdf</a>', { 'att-z1': { id: 'att-z1', name: '문서.pdf', type: 'application/pdf', data: u } });
    return !!div.querySelector('.pdf-btn-print[data-att-id="att-z1"]');
  }, pdf), 'PDF 카드에 인쇄 버튼이 있음');

  console.log('워드');
  const readyPrint = () => page.locator('button', { hasText: /^인쇄$/ }).and(page.locator(':enabled')).waitFor({ timeout: 30000 });
  for (const [name, count] of [['워드A_사업보고서_원본', 3], ['워드B_신청서양식_한글', 2]]) {
    const url = `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${fs.readFileSync(`docs/office-upgrade/samples/real/${name}.docx`).toString('base64')}`;
    await page.evaluate(([u, n]) => window.__loadDocx(u, `${n}.docx`, n, 'viewer'), [url, name]);
    await readyPrint();
    job = await printed(name, clickPrint);
    assert(job.pages === count && job.title === name, `${name}: ${job.pages}쪽으로 인쇄 (${JSON.stringify(job.sizes)})`);
    assert(!(await page.locator('.superdoc-page').count()), '인쇄용으로 만든 화면을 치움');
    assert(!job.text.includes('(https') && job.fonts.some((f) => /Carlito|Liberation/.test(f)), `대체 글꼴도 인쇄 문서에 들어감 (${job.fonts.length}개)`);
    if (count === 3) {
      assert(job.photos.length > 0 && job.photos.every((w) => w > 0), `워드 속 그림이 인쇄됨 (${job.photos})`);
      continue;
    }
    await page.evaluate(([u, n]) => { window.__SAVED_DOCX__ = undefined; return window.__loadDocx(u, `${n}.docx`, `${n}2`); }, [url, name]);
    await readyPrint();
    // 왼쪽 쪽 그림(button 안의 복사본)이 아니라 편집 중인 쪽을 누른다
    const line = page.locator('.superdoc-page .superdoc-line:not(button *)').filter({ hasText: '신청서' }).first();
    await line.click();
    await page.keyboard.press('End');
    await page.keyboard.type('EDIT777');
    await page.locator('.superdoc-page .superdoc-line:not(button *)').filter({ hasText: 'EDIT777' }).first().waitFor({ timeout: 10000 });
    await page.getByText('수정됨').first().waitFor({ timeout: 10000 });
    job = await printed(`${name}_편집기`, () => page.keyboard.press('Control+p'));
    assert(job.text.includes('EDIT777') && job.pages === count, '저장하지 않은 워드 수정 내용이 Ctrl+P로 인쇄됨');
    assert(!(await page.evaluate(() => window.__SAVED_DOCX__)), '워드도 인쇄만으로 저장되지는 않음');
    for (const width of [390, 800, 1000, 1280]) {
      await page.setViewportSize({ width, height: 900 });
      await page.waitForTimeout(300);
      const seen = await page.evaluate(() => ['.lucide-printer', '.lucide-x'].every((s) => [...document.querySelectorAll(`button ${s}`)].some((el) => {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.left >= 0 && r.right <= innerWidth && el.closest('button').contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2));
      })));
      assert(seen, `워드 편집기 ${width}px에서 인쇄와 닫기 버튼이 보임`);
      if (outDir) await page.screenshot({ path: path.join(outDir, `워드편집_${width}.png`) });
    }
  }

  for (const width of [800, 1000, 1280]) {
    await page.setViewportSize({ width, height: 900 });
    await page.evaluate((u) => window.__loadExcel(u, '표.xlsx', 'p4'), book);
    await page.waitForTimeout(700);
    const box = await page.locator('button[title="닫기 (Esc)"]').first().boundingBox();
    assert(box && box.x >= 0 && box.x + box.width <= width, `${width}px에서 닫기 버튼이 보임`);
  }
  for (const mode of ['viewer', 'editor']) {
    await page.evaluate(([u, m]) => window.__loadPdf(u, '문서.pdf', m), [pdf, mode]);
    for (const width of [390, 800, 1000, 1280]) {
      await page.setViewportSize({ width, height: 900 });
      await page.waitForTimeout(400);
      const seen = await page.evaluate(() => ['.lucide-printer', '.lucide-x'].map((s) => [...document.querySelectorAll(`button ${s}`)].some((el) => {
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.left >= 0 && r.right <= innerWidth && el.closest('button').contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2));
      })));
      if (outDir) await page.screenshot({ path: path.join(outDir, `PDF_${mode}_${width}.png`) });
      assert(seen.every(Boolean), `PDF ${mode} ${width}px에서 인쇄와 닫기 버튼이 보임 (${seen})`);
    }
  }

  for (const file of extra) {
    const name = path.basename(file).slice(0, 24);
    await page.evaluate(([u, n]) => window.__loadExcelViewer(u, `${n}.xlsx`, n), [XLSX + fs.readFileSync(file).toString('base64'), name]);
    await page.waitForTimeout(1500);
    job = await printed(name, async () => {
      await clickPrint();
      await page.waitForTimeout(1500);
      const center = page.getByText('종이 가운데로');
      if (await center.isVisible()) await center.click();
    });
    console.log(`  ${name}: ${job.pages}쪽, 앱 글꼴 사용: ${job.fonts.join(', ') || '없음'}`);
  }
  assert(outside.length === 0, `문서를 열고 인쇄하는 동안 외부로 나가는 요청이 없음 ${outside.join(' / ')}`);
  assert(errors.length === 0, `화면 오류 없음 ${errors.join(' / ')}`);
  console.log('모두 통과');
} catch (err) {
  console.error(err);
  process.exitCode = 1;
} finally {
  await browser?.close();
  await server?.close();
}
process.exit();
