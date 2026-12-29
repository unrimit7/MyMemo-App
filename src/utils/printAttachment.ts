// 메모 전체가 아니라 첨부된 엑셀·한글·PDF·워드 파일 하나만 인쇄한다. 엑셀·한셀·한글이 없는 PC에서도 브라우저만으로 끝나게 한다.
import { buildSheetPrintPages, evenSideMargins, hasUnevenSideMargins, type PrintPage } from './excelPrint';
import { parseExcelWorkbookWithStyles, type SheetPrintSetup } from './excelViewer';
import type { DocxPrintLayout } from './docxPrint';
import { detectExcelUnsupportedFeatures } from './excelLossDetector';
import { getSvgViewBoxSize, loadHwpDocument, scopeSvgIds } from './hwpViewer';
import { invalidatePdfCache, loadPdfDocument } from './pdfViewer';

const MANY_PAGES = 200;

const SERIF = 'MyMemoSerif';
const SANS = 'MyMemoSans';
const MONO = 'MyMemoMono';

/** 문서의 글꼴이 PC에 하나도 없을 때 마지막으로 쓸, 앱에 들어 있는 글꼴. 원래 글꼴이 있으면 그것이 먼저 쓰인다 */
export function withBundledFont(family: string): string {
  const names = family.split(',').map((s) => s.trim()).filter((s) => s && !/^(serif|sans-serif|monospace)$/i.test(s));
  const first = (names[0] || '').replace(/["']/g, '');
  const last = /eq$|math/i.test(first)
    ? ''
    : /굴림체|돋움체|바탕체|gulimche|dotumche|batangche|coding|consolas|courier|mono/i.test(first)
      ? MONO
      : /바탕|명조|궁서|신문|batang|myeongjo|myungjo|gungsuh|serif|times|cambria|georgia/i.test(first) && !/sans/i.test(first)
        ? SERIF
        : SANS;
  if (!last) return family;
  // 이모지 글꼴에도 숫자 모양이 들어 있어, 그 앞에 넣지 않으면 숫자가 이모지로 찍힌다
  const emoji = names.findIndex((n) => /emoji/i.test(n));
  names.splice(emoji < 0 ? names.length : emoji, 0, last);
  return [...names, last === SERIF ? 'serif' : last === MONO ? 'monospace' : 'sans-serif'].join(',');
}

function hasFont(name: string, sample: string): boolean {
  const ctx = document.createElement('canvas').getContext('2d');
  if (!ctx) return true;
  const width = (family: string) => { ctx.font = `40px ${family}`; return ctx.measureText(sample).width; };
  return ['monospace', 'serif'].some((base) => width(`'${name}', ${base}`) !== width(base));
}

const unescapeAttr = (s: string) => s.replace(/&apos;|&#39;/g, "'").replace(/&quot;/g, "'").replace(/&amp;/g, '&');

function printDocumentHtml(pages: PrintPage[], title: string): string {
  const font = (file: string) => new URL(`rhwp/fonts/${file}`, document.baseURI).href;
  const sizes = [...new Set(pages.map((p) => `${p.widthMm}x${p.heightMm}`))];
  const name = (p: PrintPage) => `s${sizes.indexOf(`${p.widthMm}x${p.heightMm}`)}`;
  return `<!DOCTYPE html><html lang="ko"><head><meta charset="UTF-8"><title>${title.replace(/[<>&"]/g, '_')}</title><style>
@font-face{font-family:${SERIF};src:url("${font('RHWPPublicBatang-Regular.woff2')}") format("woff2")}
@font-face{font-family:${SANS};font-weight:400;src:url("${font('NanumGothic-Regular.woff2')}") format("woff2")}
@font-face{font-family:${SANS};font-weight:700;src:url("${font('NanumGothic-Bold.woff2')}") format("woff2")}
@font-face{font-family:"Latin Modern Math";src:url("${font('LatinModernMath-Regular.woff2')}") format("woff2")}
@font-face{font-family:${MONO};src:url("${font('D2Coding-Regular.woff2')}") format("woff2")}
${sizes.map((s, i) => { const [w, h] = s.split('x'); return `@page s${i}{size:${w}mm ${h}mm;margin:0}.s${i}{page:s${i};width:${w}mm;height:${h}mm}`; }).join('\n')}
${sizes.length === 1 ? `@page{size:${sizes[0].split('x').map((n) => `${n}mm`).join(' ')};margin:0}` : '@page{margin:0}'}
html,body{margin:0;padding:0;background:#fff;-webkit-print-color-adjust:exact;print-color-adjust:exact}
.page{position:relative;overflow:hidden;break-after:page;break-inside:avoid;box-sizing:border-box}
.page:last-child{break-after:auto}
.page>svg{display:block;width:100%;height:100%}
.view{position:absolute;overflow:hidden;transform-origin:0 0}
.layer{position:absolute}.layer>*{position:absolute;box-sizing:border-box}
.t{display:flex;overflow:hidden;line-height:1.25;font-family:'Malgun Gothic',${SANS},sans-serif}
.t>span{flex:none}
.hf{position:absolute;display:grid;grid-template-columns:1fr 1fr 1fr;font:10pt 'Malgun Gothic',${SANS},sans-serif;white-space:pre-wrap}
.hf>:nth-child(2){text-align:center}.hf>:nth-child(3){text-align:right}
</style></head><body>${pages.map((p) => `<div class="page ${name(p)}">${p.html}</div>`).join('')}</body></html>`;
}

/**
 * 대신 쓴 글꼴이 원래보다 조금 넓어 칸을 넘치면 글자를 줄여 끝이 잘리지 않게 한다.
 * '셀에 맞춤' 칸과 숫자는 필요한 만큼, 일반 글자는 80%까지만 줄인다 (그보다 넘치면 엑셀처럼 칸에서 잘린다)
 */
function fitText(doc: Document) {
  const jobs: { el: HTMLElement; px: number }[] = [];
  doc.querySelectorAll<HTMLElement>('.t>.fit').forEach((el) => {
    const box = el.parentElement!;
    const cs = box.style;
    const roomW = parseFloat(cs.width) - parseFloat(cs.paddingLeft || '0') - parseFloat(cs.paddingRight || '0');
    const roomH = parseFloat(cs.height);
    const wraps = el.style.whiteSpace === 'pre-wrap';
    const ratio = wraps ? Math.sqrt((roomH + 1) / el.offsetHeight) : (roomW + 1) / el.offsetWidth;
    if (ratio >= 1) return;
    if (!wraps && !el.classList.contains('any') && ratio < 0.8) return;
    jobs.push({ el, px: parseFloat(el.style.fontSize) * Math.max(ratio * 0.99, wraps ? 0.8 : 0.2) });
  });
  for (const { el, px } of jobs) el.style.fontSize = `${px}px`;
}

/** 쪽들을 숨긴 프레임에 넣고 브라우저 인쇄 창을 연다. host는 버튼을 누른 창의 문서 (독립 새 창이면 그 창에서 인쇄 창이 뜬다) */
async function printPages(pages: PrintPage[], title: string, host: Document, extra: { onDone?: () => void; confirmed?: boolean; css?: string; fonts?: FontFace[] } = {}): Promise<void> {
  if (pages.length === 0) throw new Error('인쇄할 내용이 없습니다.');
  if (!extra.confirmed && pages.length > MANY_PAGES && !(host.defaultView || window).confirm(`모두 ${pages.length}쪽입니다. 인쇄할까요?`)) return;
  host.getElementById('mymemo-print-frame')?.remove();
  const frame = host.createElement('iframe');
  frame.id = 'mymemo-print-frame';
  frame.setAttribute('aria-hidden', 'true');
  frame.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden';
  host.body.appendChild(frame);
  const win = frame.contentWindow!;
  const doc = win.document;
  doc.open();
  doc.write(printDocumentHtml(pages, title));
  doc.close();
  if (extra.css) {
    // 앱의 기본 스타일보다 뒤, 쪽 크기 규칙보다 앞에 둔다
    const style = doc.createElement('style');
    style.textContent = extra.css;
    doc.head.prepend(style);
  }
  extra.fonts?.forEach((face) => { try { doc.fonts.add(face); } catch { /* 스타일로 올린 글꼴은 옮길 수 없다 */ } });
  doc.querySelectorAll('[font-family]').forEach((el) => el.setAttribute('font-family', withBundledFont(unescapeAttr(el.getAttribute('font-family') || ''))));
  doc.querySelectorAll<HTMLElement>('.t>span').forEach((el) => {
    if (el.style.fontFamily) el.style.fontFamily = withBundledFont(el.style.fontFamily);
  });
  // 배치를 한 번 계산시켜 필요한 글꼴만 받게 한 뒤, 글꼴과 그림이 준비되면 인쇄한다
  void doc.body.offsetHeight;
  await Promise.race([
    Promise.all([doc.fonts?.ready, ...Array.from(doc.images).map((img) => img.decode().catch(() => undefined))]),
    new Promise((resolve) => setTimeout(resolve, 10000)),
  ]);
  fitText(doc);
  win.addEventListener('afterprint', () => setTimeout(() => {
    frame.remove();
    extra.onDone?.();
  }, 1000));
  win.focus();
  win.print();
}

/** 좌우 여백을 어떻게 할지 묻는 작은 창. 기본 선택은 항상 '종이 가운데로'(사용자 결정, 2026-12-29). 취소하면 null */
function askSideMargins(setup: SheetPrintSetup, host: Document): Promise<'center' | 'file' | null> {
  const mm = (inch: number) => Math.round(inch * 25.4);
  const { left, right } = setup.margins!;
  const dialog = host.createElement('dialog');
  dialog.id = 'mymemo-print-margin';
  dialog.style.cssText = 'margin:auto;max-width:min(92vw,400px);padding:20px;border:1px solid #334155;border-radius:14px;background:#0f172a;color:#e2e8f0;font:14px/1.55 sans-serif';
  const button = (value: string, title: string, desc: string) =>
    `<button type="button" value="${value}" style="display:block;width:100%;margin-top:10px;padding:11px 14px;text-align:left;border:1px solid ${value === 'center' ? '#6366f1' : '#475569'};border-radius:10px;background:${value === 'center' ? '#312e81' : '#1e293b'};color:inherit;cursor:pointer"><b>${title}</b><br><span style="font-size:12px;color:#94a3b8">${desc}</span></button>`;
  dialog.innerHTML =
    `<b style="font-size:15px">인쇄 위치</b><div style="margin-top:4px;font-size:13px;color:#cbd5e1">이 파일은 왼쪽 여백 ${mm(left)}mm, 오른쪽 여백 ${mm(right)}mm로 저장되어 있습니다.</div>` +
    button('center', '종이 가운데로 (기본)', `양쪽 여백을 ${mm((left + right) / 2)}mm로 똑같이 맞춥니다. 파일은 바뀌지 않습니다.`) +
    button('file', '파일 여백 그대로', '파일에 저장된 여백대로 인쇄합니다.') +
    '<button type="button" value="" style="display:block;margin:14px 0 0 auto;padding:6px 12px;border:0;background:none;color:#94a3b8;cursor:pointer">취소</button>';
  host.body.appendChild(dialog);
  return new Promise((resolve) => {
    dialog.addEventListener('click', (e) => {
      const picked = (e.target as HTMLElement).closest('button');
      if (picked) dialog.close(picked.value);
    });
    dialog.addEventListener('close', () => {
      const value = dialog.returnValue;
      dialog.remove();
      resolve(value === 'center' || value === 'file' ? value : null);
    });
    dialog.showModal();
    dialog.querySelector<HTMLButtonElement>('button[value="center"]')?.focus();
  });
}

/** 여백을 고르는 창이 떠 있으면 Esc는 그 창만 닫아야 한다 */
export function isPrintDialogOpen(): boolean {
  return !!document.getElementById('mymemo-print-margin');
}

export async function printExcelAttachment(data: string, title: string, sheetName?: string, host: Document = document): Promise<void> {
  const parsed = await parseExcelWorkbookWithStyles(data);
  const sheet = sheetName && parsed.sheets[sheetName] ? sheetName : parsed.sheetNames[0];
  if (data.startsWith('data:') && /\.xls[xm]$/i.test(title)) {
    const report = await detectExcelUnsupportedFeatures(data);
    const missing = [report.hasCharts ? '차트' : '', report.hasUnpreservedDrawings ? '도형' : ''].filter(Boolean).join('·');
    if (missing && !(host.defaultView || window).confirm(`이 파일에 있는 ${missing}은(는) 인쇄에 나오지 않습니다. 나머지만 인쇄할까요?`)) return;
  }
  // 파일의 좌우 여백이 다르면(예: 철할 자리) 한쪽으로 치우쳐 보이므로 가운데로 맞출지 고르게 한다. 파일의 여백 값은 바꾸지 않는다
  const setup = parsed.printSetups?.[sheet];
  if (setup && hasUnevenSideMargins(setup)) {
    const choice = await askSideMargins(setup, host);
    if (!choice) return;
    if (choice === 'center') parsed.printSetups = { ...parsed.printSetups, [sheet]: evenSideMargins(setup) };
  }
  await printPages(buildSheetPrintPages(parsed, sheet, title), title.replace(/\.[^.]+$/, ''), host);
}

/** 1mm 안쪽으로 어긋난 쪽 크기를 프린터가 알아보는 표준 용지로 맞춘다. 표준 용지가 아니면 null */
export function standardPaper(w: number, h: number): [number, number] | null {
  for (const [a, b] of [[210, 297], [297, 420], [148, 210], [257, 364], [182, 257], [215.9, 279.4], [215.9, 355.6]]) {
    if (Math.abs(Math.min(w, h) - a) < 1 && Math.abs(Math.max(w, h) - b) < 1) return w < h ? [a, b] : [b, a];
  }
  return null;
}

/** 쪽 그림을 놓을 자리(mm). 발표 자료처럼 표준 용지가 아닌 쪽은 A4 가운데에 놓고, 종이보다 크면 줄인다 */
export function placeOnPaper(w: number, h: number): { paper: [number, number]; left: number; top: number; width: number; height: number } {
  const same = standardPaper(w, h);
  if (same) return { paper: same, left: 0, top: 0, width: same[0], height: same[1] };
  const paper: [number, number] = w > h ? [297, 210] : [210, 297];
  const scale = Math.min(1, paper[0] / w, paper[1] / h);
  const [width, height] = [w * scale, h * scale];
  return { paper, left: (paper[0] - width) / 2, top: (paper[1] - height) / 2, width, height };
}

const PDF_PRINT_DPI = 200;
let pdfPrintSerial = 0;

/** PDF의 모든 쪽을 인쇄용 그림으로 그려 인쇄한다. source는 첨부 데이터 주소 또는 편집기가 만든 PDF 바이트 */
export async function printPdfAttachment(source: string | Uint8Array, title: string, host: Document = document): Promise<void> {
  const urls: string[] = [];
  const keep = (blob: Blob) => { const url = URL.createObjectURL(blob); urls.push(url); return url; };
  const release = () => urls.forEach((url) => URL.revokeObjectURL(url));
  // 화면에 떠 있는 문서와 섞이지 않게 인쇄용으로 따로 열고, 끝나면 바로 닫는다
  const key = `print-${++pdfPrintSerial}`;
  try {
    const doc = await loadPdfDocument(typeof source === 'string' ? source : keep(new Blob([source as any], { type: 'application/pdf' })), key);
    if (doc.numPages > MANY_PAGES && !(host.defaultView || window).confirm(`모두 ${doc.numPages}쪽입니다. 인쇄할까요?`)) return release();
    const pages: PrintPage[] = [];
    const canvas = document.createElement('canvas');
    for (let p = 1; p <= doc.numPages; p++) {
      const page = await doc.getPage(p);
      const size = page.getViewport({ scale: 1 });
      const spot = placeOnPaper((size.width * 25.4) / 72, (size.height * 25.4) / 72);
      // 도면처럼 아주 큰 쪽도 브라우저의 캔버스 한도를 넘지 않게 한다
      const dots = Math.min(((spot.width / 25.4) * PDF_PRINT_DPI) / size.width, 4096 / Math.max(size.width, size.height));
      const viewport = page.getViewport({ scale: dots });
      canvas.width = Math.round(viewport.width);
      canvas.height = Math.round(viewport.height);
      const ctx = canvas.getContext('2d')!;
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport, intent: 'print' } as any).promise;
      const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.93));
      if (!blob) throw new Error(`${p}쪽을 그리지 못했습니다.`);
      page.cleanup();
      pages.push({
        widthMm: spot.paper[0],
        heightMm: spot.paper[1],
        html: `<img src="${keep(blob)}" alt="" style="position:absolute;left:${spot.left}mm;top:${spot.top}mm;width:${spot.width}mm;height:${spot.height}mm">`,
      });
    }
    canvas.width = canvas.height = 0;
    await printPages(pages, title.replace(/\.[^.]+$/, ''), host, { onDone: release, confirmed: true });
  } catch (err) {
    release();
    throw err;
  } finally {
    invalidatePdfCache(key);
  }
}

/** 워드 문서의 모든 쪽을 인쇄한다. source는 첨부 데이터 주소 또는 편집기가 내보낸 파일 */
export async function printDocxAttachment(source: string | Blob, title: string, host: Document = document): Promise<void> {
  const { layoutDocxForPrint } = await import('./docxPrint');
  const layout: DocxPrintLayout = await layoutDocxForPrint(source);
  const pages = layout.pages.map(({ widthPx, heightPx, html }): PrintPage => {
    const [w, h] = [(widthPx * 25.4) / 96, (heightPx * 25.4) / 96];
    const [widthMm, heightMm] = standardPaper(w, h) || [w, h];
    return { widthMm, heightMm, html: `<div class="word">${html}</div>` };
  });
  const css = `*,*::before,*::after{box-sizing:border-box}
${layout.css}
.word,.word .superdoc-layout{position:absolute;inset:0;margin:0;padding:0;background:none}
.word .superdoc-page{position:absolute!important;left:0!important;top:0!important;margin:0!important;border:0!important;box-shadow:none!important;content-visibility:visible!important}`;
  await printPages(pages, title.replace(/\.[^.]+$/, ''), host, { css, fonts: layout.fonts });
}

function svgPage(svg: string): PrintPage {
  const size = getSvgViewBoxSize(svg) || { width: 793.7, height: 1122.5 };
  const mm = (px: number) => Math.round((px * 25.4 * 10) / 96) / 10;
  const [w, h] = standardPaper(mm(size.width), mm(size.height)) || [mm(size.width), mm(size.height)];
  return { widthMm: w, heightMm: h, html: scopeSvgIds(svg) };
}

export async function printHwpSvgPages(svgs: string[], title: string, host: Document = document): Promise<void> {
  // 한글 수식의 글자는 한글 프로그램의 수식 글꼴에만 있는 기호라, 글꼴이 없으면 다른 모양으로 찍힌다
  if (svgs.some((s) => /font-family="HyhwpEQ"/.test(s)) && !hasFont('HyhwpEQ', '\ue0fc\ue047')
    && !(host.defaultView || window).confirm('이 PC에는 한글 수식 글꼴이 없어 문서 속 수식이 깨져 인쇄될 수 있습니다. 그대로 인쇄할까요?')) return;
  await printPages(svgs.map(svgPage), title.replace(/\.[^.]+$/, ''), host);
}

export async function printHwpAttachment(data: string, title: string, attId?: string, host: Document = document): Promise<void> {
  const doc = await loadHwpDocument(data, attId);
  const svgs = Array.from({ length: doc.pageCount() }, (_, i) => doc.renderPageSvgWithProfile(i, 'print'));
  await printHwpSvgPages(svgs, title, host);
}

/** 메모 카드의 [인쇄] 버튼. 엑셀은 카드에서 보고 있는 시트를 인쇄한다 */
export async function printFromCard(kind: string, data: string, title: string, attId: string, button: HTMLElement): Promise<void> {
  const host = button.ownerDocument;
  if (kind === 'docx') return printDocxAttachment(data, title, host);
  if (kind === 'pdf') return printPdfAttachment(data, title, host);
  if (kind === 'hwp') return printHwpAttachment(data, title, attId, host);
  const pill = button.closest('.excel-inline-viewer')?.querySelector('.excel-sheet-pill[data-active="true"]');
  return printExcelAttachment(data, title, pill?.getAttribute('data-sheet-name') || undefined, host);
}

export function printErrorMessage(err: unknown): string {
  return `인쇄하지 못했습니다: ${err instanceof Error ? err.message : '알 수 없는 오류'}`;
}
