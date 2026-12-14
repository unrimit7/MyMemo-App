// 워드 첨부 카드 점검: 카드 글자색·표 음영이 '크게 보기'(원본 서식)와 같은지, 독립 새 창에서 카드가 창 높이를 채우는지 확인하는 스크립트
// 실행: 빌드(npm.cmd run build) 후 node scripts/run_docx_card_style_playwright.mjs  (DOCX=파일경로 로 다른 문서 지정, OUT=폴더 로 화면 저장)
import { chromium } from 'playwright-core';
import { spawn, execSync } from 'child_process';
import path from 'path';
import fs from 'fs';
import { fileURLToPath } from 'url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const docx = process.env.DOCX || path.join(root, 'docs', 'office-upgrade', 'samples', 'real', '워드A_사업보고서_원본.docx');
const outDir = process.env.OUT || '';
const PORT = 5198;
const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const timer = setTimeout(() => { console.error('[TIMEOUT] 5분 초과, 강제 종료'); process.exit(2); }, 300000);
timer.unref();

let failed = 0;
const check = (name, ok, detail = '') => { if (!ok) failed++; console.log(`${ok ? '✅' : '❌'} ${name} ${detail}`); };
const shot = (page, name) => (outDir ? page.screenshot({ path: path.join(outDir, `${name}.png`) }) : null);

async function startVite() {
  const proc = spawn('npx', ['vite', 'preview', '--port', String(PORT), '--strictPort'], { cwd: root, shell: true, stdio: 'ignore' });
  for (let i = 0; i < 60; i++) {
    if (await fetch(`http://localhost:${PORT}/`).then((r) => r.ok).catch(() => false)) return proc;
    await new Promise((r) => setTimeout(r, 500));
  }
  throw new Error('Vite 30초 시간 초과');
}

// 문서 안 문단·표·칸·그림의 눈에 보이는 서식을 순서대로 모은다
const collectStyles = (sel) => Array.from(document.querySelectorAll(`${sel} section`)).flatMap((sec) =>
  Array.from(sec.querySelectorAll('p, span, table, tr, td, li, ol, img')).map((el) => {
    const s = getComputedStyle(el);
    return [el.tagName, s.color, s.backgroundColor, s.fontSize, s.lineHeight, s.fontWeight, s.marginTop, s.marginBottom, s.paddingTop, s.paddingLeft,
      s.borderTopWidth, s.borderTopColor, s.textAlign, s.verticalAlign, s.wordBreak, s.minWidth, s.maxHeight, s.borderRadius].join('|');
  }));

async function compare(page, label) {
  await page.waitForSelector('.docx-inline-viewer .docx-container:not(.hidden) section', { timeout: 30000 });
  await page.mouse.move(2, 2);
  const card = await page.evaluate(collectStyles, '.docx-inline-viewer');
  await shot(page, `card_${label}`);
  await page.locator('.docx-btn-fullscreen').first().click();
  await page.waitForSelector('.docx-render-wrapper section', { timeout: 30000 });
  await page.waitForTimeout(1000);
  const viewer = await page.evaluate(collectStyles, '.docx-render-wrapper');
  await page.locator('.docx-render-wrapper table').first().scrollIntoViewIfNeeded().catch(() => {});
  await shot(page, `viewer_${label}`);
  await page.locator('button[title="닫기 (Esc)"]').last().click(); // 새 창에서는 Esc가 메인 창으로 가지 않아 버튼으로 닫는다
  const diff = card.map((c, i) => [c, viewer[i]]).filter(([a, b]) => a !== b);
  check(`[${label}] 카드 서식 = 크게 보기 서식`, card.length > 0 && card.length === viewer.length && diff.length === 0, `요소 ${card.length}/${viewer.length}, 다른 요소 ${diff.length}`);
  if (diff.length) console.log('   카드  ', diff[0][0], '\n   뷰어  ', diff[0][1]);
  return viewer;
}

async function run() {
  let vite; let browser;
  if (outDir) fs.mkdirSync(outDir, { recursive: true });
  try {
    vite = await startVite();
    browser = await chromium.launch({ executablePath: 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe', headless: true });
    const ctx = await browser.newContext({ viewport: { width: 1600, height: 900 } });
    const page = await ctx.newPage();
    page.on('dialog', (d) => d.accept().catch(() => {}));
    await page.goto(`http://localhost:${PORT}/`, { waitUntil: 'domcontentloaded' });
    await page.waitForTimeout(2500);
    const data = `data:${MIME};base64,${fs.readFileSync(docx).toString('base64')}`;
    await page.evaluate(async ({ data, mime }) => {
      await new Promise((resolve, reject) => {
        const req = indexedDB.open('MyMemo_DB');
        req.onsuccess = () => {
          const tx = req.result.transaction(['projects', 'notes'], 'readwrite');
          const t = '2026-12-14T00:00:00.000Z';
          tx.objectStore('notes').clear(); // 예시 메모를 치워 '플로팅' 버튼이 점검 메모를 열게 한다
          tx.objectStore('projects').put({ id: 'proj-docx', name: 'DOCX', createdAt: t, isLocalOnly: true });
          tx.objectStore('notes').put({
            id: 'note-docx', projectId: 'proj-docx', title: '워드 카드 점검', content: '# 📄 시험.docx\n\n[📄 워드: 시험.docx](attachment:att-d)\n',
            attachments: { 'att-d': { id: 'att-d', name: '시험.docx', type: mime, data } }, isLocalOnly: true, syncStatus: 'synced', createdAt: t, updatedAt: t,
          });
          tx.oncomplete = resolve; tx.onerror = reject;
        };
        req.onerror = reject;
      });
      localStorage.setItem('mymemo_active_note_id', 'note-docx');
      localStorage.setItem('mymemo_active_project_id', 'ALL');
    }, { data, mime: MIME });
    await page.reload({ waitUntil: 'domcontentloaded' });

    const reference = await compare(page, '어두운 테마');
    await page.evaluate(() => document.documentElement.setAttribute('data-theme', 'light'));
    await compare(page, '밝은 테마');
    await page.evaluate(() => document.documentElement.removeAttribute('data-theme'));

    // 독립 새 창
    await page.locator('button[title^="이 메모를 화면 내 플로팅"]').first().click();
    await page.locator('button[title^="브라우저 밖 독립 새 창(OS 팝업)으로 분리"]').first().click();
    await page.waitForTimeout(2000);
    const pop = ctx.pages().at(-1);
    await pop.waitForSelector('.docx-container:not(.hidden) section', { timeout: 5000 });
    // 새 창의 카드와 크게 보기도 메인 창과 서식이 같아야 한다 (새 창이 호환 모드면 표가 글자색을 물려받지 못한다)
    const popViewer = await compare(pop, '새 창');
    const popDiff = popViewer.map((v, i) => [v, reference[i]]).filter(([x, y]) => x !== y);
    check('[새 창] 크게 보기 서식 = 메인 창 크게 보기 서식', popViewer.length === reference.length && popDiff.length === 0, `요소 ${popViewer.length}/${reference.length}, 다른 요소 ${popDiff.length}`);
    if (popDiff.length) console.log('   새 창  ', popDiff.find(([x]) => x.startsWith('TABLE'))?.[0], '\n   메인   ', popDiff.find(([x]) => x.startsWith('TABLE'))?.[1]);
    for (const [w, h] of [[1280, 800], [960, 760], [1600, 1000], [700, 500]]) {
      await pop.setViewportSize({ width: w, height: h });
      await pop.waitForTimeout(600);
      const m = await pop.evaluate(() => {
        const pv = document.querySelector('.markdown-preview');
        pv.scrollTop = 0;
        const r = document.querySelector('.docx-inline-viewer').getBoundingClientRect();
        return { gap: Math.round(innerHeight - r.bottom), cardH: Math.round(r.height), outerScroll: pv.scrollHeight - pv.clientHeight };
      });
      await shot(pop, `popout_${w}x${h}`);
      check(`[새 창 ${w}x${h}] 카드가 창 아래까지 채움`, m.gap >= 0 && m.gap <= 48 && m.outerScroll <= 1, JSON.stringify(m));
    }

    // 창 복귀·닫기 동작
    const popoutBtn = page.locator('button[title^="브라우저 밖 독립 새 창(OS 팝업)으로 분리"]').first();
    await pop.locator('button[title^="브라우저 화면 안으로"]').click();
    await page.waitForTimeout(800);
    check('[새 창] 내부 창으로 복귀', pop.isClosed() && (await popoutBtn.count()) === 1);
    await popoutBtn.click();
    await page.waitForTimeout(1500);
    const pop2 = ctx.pages().at(-1);
    await pop2.evaluate(() => window.close());
    await page.waitForTimeout(800);
    check('[새 창] X로 닫으면 메인 창에서도 정리', pop2.isClosed() && (await popoutBtn.count()) === 0);
  } catch (e) {
    failed++;
    console.error('[오류]', e);
  } finally {
    if (browser) await browser.close().catch(() => {});
    if (vite) try { execSync(`taskkill /pid ${vite.pid} /T /F`, { stdio: 'ignore' }); } catch { /* 이미 종료 */ }
    process.exit(failed ? 1 : 0);
  }
}

run();
