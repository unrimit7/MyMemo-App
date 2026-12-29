// 엑셀·한셀 첨부의 시트 하나를 파일에 들어 있는 인쇄 설정(용지·방향·배율·여백·가운데 맞춤)대로 쪽 단위 HTML로 만든다.
// 화면용 표와 달리 모든 칸을 절대 좌표로 놓아, 글자가 길어도 행 높이가 늘어나 쪽이 밀리는 일이 없다.
import {
  borderCss,
  buildMergeMap,
  type CellMergeRange,
  type CellVisualInfo,
  type ParsedWorkbook,
  type SheetPrintSetup,
} from './excelViewer';
import { autoRowPx } from './excelMetrics';

export interface PrintPage {
  widthMm: number;
  heightMm: number;
  html: string;
}

const PX_PER_MM = 96 / 25.4;
/** 엑셀 용지 번호 → mm. 없는 번호는 A4 */
const PAPER_MM: Record<number, [number, number]> = {
  1: [215.9, 279.4], 5: [215.9, 355.6], 7: [184.2, 266.7], 8: [297, 420], 9: [210, 297], 11: [148, 210], 12: [257, 364], 13: [182, 257],
};

/** 파일에 적힌 왼쪽·오른쪽 여백이 눈에 띄게(2mm 넘게) 다른지 */
export function hasUnevenSideMargins(setup?: SheetPrintSetup): boolean {
  const m = setup?.margins;
  return !!m && Math.abs(m.left - m.right) * 25.4 > 2;
}

/** 왼쪽·오른쪽 여백의 합은 그대로 두고 똑같이 나눈다. 인쇄 폭과 배율은 바뀌지 않는다 */
export function evenSideMargins(setup: SheetPrintSetup): SheetPrintSetup {
  const m = setup.margins;
  if (!m) return setup;
  const side = (m.left + m.right) / 2;
  return { ...setup, horizontalCentered: true, margins: { ...m, left: side, right: side } };
}

export function escapeHtml(s: unknown): string {
  return String(s ?? '').replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
}

/** 쪽 나누기: 크기 목록을 한 쪽에 들어가는 만큼씩 [시작, 끝) 으로 자른다. breaks는 그 앞에서 강제로 나눌 위치 */
export function paginate(sizes: number[], capacity: number, breaks: Set<number> = new Set(), laterCapacity = capacity): [number, number][] {
  const out: [number, number][] = [];
  let start = 0;
  let used = 0;
  for (let i = 0; i < sizes.length; i++) {
    const cap = out.length === 0 ? capacity : laterCapacity;
    if (i > start && (used + sizes[i] > cap + 0.5 || breaks.has(i))) {
      out.push([start, i]);
      start = i;
      used = 0;
    }
    used += sizes[i];
  }
  if (sizes.length > start) out.push([start, sizes.length]);
  return out;
}

function colIndex(letters: string): number {
  return [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
}

/** 'A1:H40' 또는 여러 영역 'A1:B2&&D1:E5' → 영역 목록 */
export function parsePrintAreas(area: string | undefined): CellMergeRange[] {
  const out: CellMergeRange[] = [];
  for (const part of (area || '').split(/&&|,/)) {
    const m = part.replace(/^.*!/, '').replace(/\$/g, '').match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
    if (m) out.push({ s: { c: colIndex(m[1]), r: +m[2] - 1 }, e: { c: colIndex(m[3] || m[1]), r: +(m[4] || m[2]) - 1 } });
  }
  return out;
}

/** 머리글·바닥글 코드(&L&C&R, &P, &N, &D …)를 왼쪽·가운데·오른쪽 글로 바꾼다. 글꼴 지정 코드는 뺀다 */
export function headerFooterText(code: string | undefined, info: { page: number; pages: number; sheet: string; file: string; now: Date }): [string, string, string] {
  const out: [string, string, string] = ['', '', ''];
  let at = 1;
  const re = /&"[^"]*"|&K[0-9A-Fa-f]{6}|&\d+|&(.)|([^&]+)/gs;
  for (const m of (code || '').matchAll(re)) {
    if (m[2] !== undefined) { out[at] += m[2]; continue; }
    switch (m[1]) {
      case 'L': at = 0; break;
      case 'C': at = 1; break;
      case 'R': at = 2; break;
      case 'P': out[at] += info.page; break;
      case 'N': out[at] += info.pages; break;
      case 'A': out[at] += info.sheet; break;
      case 'F': out[at] += info.file; break;
      case 'D': out[at] += info.now.toLocaleDateString('ko-KR'); break;
      case 'T': out[at] += info.now.toLocaleTimeString('ko-KR', { hour: '2-digit', minute: '2-digit' }); break;
      case '&': out[at] += '&'; break;
    }
  }
  return out;
}

let measureCtx: CanvasRenderingContext2D | null | undefined;
function textWidth(text: string, px: number, bold: boolean, font: string): number {
  if (measureCtx === undefined) {
    try { measureCtx = document.createElement('canvas').getContext('2d'); } catch { measureCtx = null; }
  }
  if (!measureCtx) return [...text].reduce((n, ch) => n + (ch.charCodeAt(0) > 0x2e80 ? 1 : 0.55), 0) * px;
  measureCtx.font = `${bold ? 'bold ' : ''}${px}px '${font}', 'Malgun Gothic', '나눔고딕', sans-serif`;
  return measureCtx.measureText(text).width;
}

const fontPx = (v?: CellVisualInfo) => ((v?.fontSize || 11) * 96) / 72;
const safeFont = (name?: string) => (name || '').replace(/["'<>;&\\]/g, '');

type Side = 'top' | 'bottom' | 'left' | 'right';

export function buildSheetPrintPages(parsed: ParsedWorkbook, sheetName: string, fileName: string, now = new Date()): PrintPage[] {
  const rows = parsed.sheets[sheetName] || [];
  const styles = parsed.cellStyles?.[sheetName];
  const layout = parsed.layouts?.[sheetName];
  const setup: SheetPrintSetup = parsed.printSetups?.[sheetName] || {};
  const merges = parsed.merges?.[sheetName] || [];
  const mergeMap = buildMergeMap(merges);
  const hiddenRows = new Set(parsed.hiddenRows?.[sheetName] || []);
  const hiddenCols = new Set(parsed.hiddenCols?.[sheetName] || []);
  const at = (r: number, c: number) => styles?.[r]?.[c];
  const textOf = (r: number, c: number) => {
    const f = at(r, c)?.formattedText;
    return f !== undefined ? f : String(rows[r]?.[c] ?? '');
  };

  // 1. 인쇄할 범위: 지정된 인쇄 영역, 없으면 A1부터 내용이 있는 마지막 칸까지
  let areas = parsePrintAreas(setup.printArea);
  if (areas.length === 0) {
    let r1 = -1;
    let c1 = -1;
    rows.forEach((row, r) => {
      const n = Math.max(row.length, styles?.[r]?.length || 0);
      for (let c = 0; c < n; c++) {
        const v = at(r, c);
        if (textOf(r, c).trim() !== '' || v?.bgColor || v?.border) {
          r1 = Math.max(r1, r);
          c1 = Math.max(c1, c);
        }
      }
    });
    layout?.images.forEach((im) => {
      r1 = Math.max(r1, im.to.row - (im.to.rowOffset <= 0 ? 1 : 0));
      c1 = Math.max(c1, im.to.column - (im.to.columnOffset <= 0 ? 1 : 0));
    });
    for (const m of merges) {
      if (textOf(m.s.r, m.s.c).trim() !== '') {
        r1 = Math.max(r1, m.e.r);
        c1 = Math.max(c1, m.e.c);
      }
    }
    if (r1 < 0) return [];
    areas = [{ s: { r: 0, c: 0 }, e: { r: r1, c: c1 } }];
  }
  const maxR = Math.max(...areas.map((a) => a.e.r), ...(layout?.images || []).map((i) => i.to.row));
  const maxC = Math.max(...areas.map((a) => a.e.c), ...(layout?.images || []).map((i) => i.to.column));

  // 2. 열·행 크기와 누적 위치
  const colW: number[] = [];
  for (let c = 0; c <= maxC; c++) {
    let w = parsed.colWidths?.[sheetName]?.[c] ?? layout?.defaultColPx;
    if (w === undefined) {
      // 너비 정보가 없는 csv·xls: 내용 길이에 맞춘다
      w = 56;
      for (let r = 0; r < Math.min(rows.length, 500); r++) {
        if (!mergeMap.has(`${r},${c}`)) w = Math.max(w, Math.min(320, textWidth(textOf(r, c), fontPx(), false, '') + 10));
      }
    }
    colW.push(hiddenCols.has(c) ? 0 : w);
  }
  const rowH: number[] = [];
  for (let r = 0; r <= maxR; r++) {
    let h = parsed.rowHeights?.[sheetName]?.[r];
    if (h === undefined) {
      // 높이가 적혀 있지 않은 행은 엑셀처럼 가장 큰 글자와 줄 수에 맞춘다
      h = layout?.defaultRowPx ?? 20;
      for (let c = 0; c <= maxC; c++) {
        const text = textOf(r, c);
        const merge = mergeMap.get(`${r},${c}`);
        if (!text || merge?.isCovered || (merge && merge.rowSpan > 1)) continue;
        const v = at(r, c);
        const px = fontPx(v);
        let lines = 0;
        let wide = 0;
        for (let i = c; i < c + (merge?.colSpan || 1); i++) wide += colW[i] || 0;
        for (const line of text.split('\n')) {
          lines += v?.wrap || !layout ? Math.max(1, Math.ceil(textWidth(line, px, !!v?.bold, safeFont(v?.fontName)) / Math.max(1, wide - 4))) : 1;
        }
        h = Math.max(h, autoRowPx(v?.fontSize || 11, 0), Math.ceil(lines * px * 1.25) + 2);
      }
    }
    rowH.push(hiddenRows.has(r) ? 0 : h);
  }
  const X = [0];
  for (const w of colW) X.push(X[X.length - 1] + w);
  const Y = [0];
  for (const h of rowH) Y.push(Y[Y.length - 1] + h);
  const cx = (c: number) => X[Math.min(c, X.length - 1)];
  const ry = (r: number) => Y[Math.min(r, Y.length - 1)];

  // 3. 한 구역(행 r0~r1, 열 c0~c1)을 시트 좌표 그대로 그린다
  const mergeAt = new Map<string, CellMergeRange>();
  for (const m of merges) for (let r = m.s.r; r <= Math.min(m.e.r, maxR); r++) for (let c = m.s.c; c <= Math.min(m.e.c, maxC); c++) mergeAt.set(`${r},${c}`, m);
  const single = (r: number, c: number): CellMergeRange => mergeAt.get(`${r},${c}`) || { s: { r, c }, e: { r, c } };
  const gridLine = setup.showGridLines || !layout ? '1px solid #bfbfbf' : '';
  const sideOf = (r: number, c: number, side: Side) => (r < 0 || c < 0 ? undefined : at(r, c)?.border?.sides?.[side]);
  const weight = (s?: { style: string }) => (!s ? 0 : /thick|double/.test(s.style) ? 3 : /medium/i.test(s.style) ? 2 : 1);
  const edge = (a: ReturnType<typeof sideOf>, b: ReturnType<typeof sideOf>) => {
    const s = weight(b) > weight(a) ? b : a;
    return s ? borderCss(s.style, s.color).replace(/^1\.5px solid/, '1px solid') : gridLine;
  };

  const renderRegion = (r0: number, r1: number, c0: number, c1: number): string => {
    const back: string[] = [];
    const text: string[] = [];
    const lines: string[] = [];
    const seen = new Set<CellMergeRange>();
    for (let r = r0; r < r1; r++) {
      if (!rowH[r]) continue;
      for (let c = c0; c < c1; c++) {
        if (!colW[c]) continue;
        const m = single(r, c);
        if (seen.has(m)) continue;
        seen.add(m);
        const v = at(m.s.r, m.s.c);
        const x = cx(m.s.c);
        const y = ry(m.s.r);
        const w = cx(m.e.c + 1) - x;
        const h = ry(m.e.r + 1) - y;
        if (v?.bgColor && !/^#?ffffff$/i.test(v.bgColor)) {
          back.push(`<div style="left:${x}px;top:${y}px;width:${w}px;height:${h}px;background:${v.bgColor}"></div>`);
        }
        const value = textOf(m.s.r, m.s.c);
        if (!value) continue;
        const align = v?.align || (typeof rows[m.s.r]?.[m.s.c] === 'number' ? 'right' : 'left');
        const wraps = !!v?.wrap || !layout;
        const isText = !v?.rawType || v.rawType === 'string';
        const merged = m.e.c > m.s.c || m.e.r > m.s.r;
        // 줄 바꿈이 없는 글자는 엑셀처럼 옆 빈칸 위로 이어진다
        let left = x;
        let right = x + w;
        const spills = isText && !wraps && !merged && !v?.shrink && !v?.rotation;
        if (spills) {
          const free = (cc: number) => cc >= 0 && cc <= maxC && !textOf(r, cc) && !mergeAt.has(`${r},${cc}`);
          if (align !== 'right') for (let cc = c + 1; free(cc); cc++) right = cx(cc + 1);
          if (align !== 'left') for (let cc = c - 1; free(cc); cc--) left = cx(cc);
          if (align === 'center') {
            const half = Math.min(x - left, right - x - w);
            left = x - half;
            right = x + w + half;
          }
        }
        const pad = 2 + (v?.indent || 0) * 9;
        const runs = v?.richTextRuns?.length
          ? v.richTextRuns.map((run) => `<span style="${run.color ? `color:${run.color};` : ''}font-weight:${run.bold ? 700 : 400};font-style:${run.italic ? 'italic' : 'normal'};${run.size ? `font-size:${(run.size * 96) / 72}px;` : ''}">${escapeHtml(run.text)}</span>`).join('')
          : escapeHtml(value);
        const deco = [v?.underline ? 'underline' : '', v?.strike ? 'line-through' : ''].filter(Boolean).join(' ');
        const font = safeFont(v?.fontName);
        let turn = '';
        if (v?.rotation === 'vertical') turn = 'writing-mode:vertical-rl;text-orientation:upright;';
        else if (v?.rotation === 90) turn = 'writing-mode:vertical-rl;transform:rotate(180deg);';
        else if (v?.rotation === -90) turn = 'writing-mode:vertical-rl;';
        else if (v?.rotation) turn = `transform:rotate(${-v.rotation}deg);`;
        const justify = align === 'right' ? 'flex-end' : align === 'center' || turn ? 'center' : 'flex-start';
        const items = v?.valign === 'top' ? 'flex-start' : v?.valign === 'middle' ? 'center' : 'flex-end';
        text.push(
          `<div class="t" style="left:${left}px;top:${y}px;width:${right - left}px;height:${h}px;justify-content:${justify};align-items:${items};padding:0 ${align === 'right' ? pad : 2}px 0 ${align === 'left' ? pad : 2}px">` +
          `<span class="${turn ? '' : 'fit'}${v?.shrink || !isText ? ' any' : ''}" style="${font ? `font-family:'${font}','Malgun Gothic',sans-serif;` : ''}font-size:${Math.round(fontPx(v) * 100) / 100}px;` +
          `color:${v?.textColor || '#000'};${v?.bold ? 'font-weight:700;' : ''}${v?.italic ? 'font-style:italic;' : ''}${deco ? `text-decoration:${deco};` : ''}text-align:${align};` +
          `white-space:${wraps ? 'pre-wrap;max-width:100%;overflow-wrap:anywhere' : 'pre'};${turn}">${runs}</span></div>`
        );
      }
    }
    // 테두리: 칸 경계마다 한 번만, 같은 모양이 이어지면 한 줄로
    const flushRuns = (n0: number, n1: number, css: (i: number) => string, draw: (from: number, to: number, css: string) => void) => {
      let from = n0;
      let cur = '';
      for (let i = n0; i <= n1; i++) {
        const next = i < n1 ? css(i) : '';
        if (next !== cur) {
          if (cur) draw(from, i, cur);
          from = i;
          cur = next;
        }
      }
    };
    const thick = (css: string) => parseFloat(css) || 1;
    const same = (r: number, c: number, r2: number, c2: number) => {
      const m = mergeAt.get(`${r},${c}`);
      return !!m && m === mergeAt.get(`${r2},${c2}`);
    };
    const prevShown = (i: number, size: number[]) => { let p = i - 1; while (p >= 0 && !size[p]) p--; return p; };
    for (let r = r0; r <= r1; r++) {
      if (r < r1 && !rowH[r]) continue;
      const up = prevShown(r, rowH);
      flushRuns(c0, c1, (c) => (!colW[c] || same(r, c, up, c) ? '' : edge(sideOf(r, c, 'top'), sideOf(up, c, 'bottom'))), (a, b, css) => {
        lines.push(`<div style="left:${cx(a)}px;top:${ry(r) - thick(css) / 2}px;width:${cx(b) - cx(a)}px;border-top:${css}"></div>`);
      });
    }
    for (let c = c0; c <= c1; c++) {
      if (c < c1 && !colW[c]) continue;
      const before = prevShown(c, colW);
      flushRuns(r0, r1, (r) => (!rowH[r] || same(r, c, r, before) ? '' : edge(sideOf(r, c, 'left'), sideOf(r, before, 'right'))), (a, b, css) => {
        lines.push(`<div style="left:${cx(c) - thick(css) / 2}px;top:${ry(a)}px;height:${ry(b) - ry(a)}px;border-left:${css}"></div>`);
      });
    }
    const pics = (layout?.images || []).map((im) => {
      const x = cx(im.from.column) + im.from.columnOffset;
      const y = ry(im.from.row) + im.from.rowOffset;
      const w = cx(im.to.column) + im.to.columnOffset - x;
      const h = ry(im.to.row) + im.to.rowOffset - y;
      return w > 0 && h > 0 && x < cx(c1) && x + w > cx(c0) && y < ry(r1) && y + h > ry(r0)
        ? `<img src="${im.dataUrl}" alt="" style="left:${x}px;top:${y}px;width:${w}px;height:${h}px">` : '';
    });
    return back.join('') + text.join('') + lines.join('') + pics.join('');
  };

  // 4. 용지와 배율
  const [pw, ph] = PAPER_MM[setup.paperSize || 9] || PAPER_MM[9];
  const landscape = setup.orientation === 'landscape';
  const widthMm = landscape ? ph : pw;
  const heightMm = landscape ? pw : ph;
  const mg = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3, ...setup.margins };
  const availW = widthMm * PX_PER_MM - (mg.left + mg.right) * 96;
  const availH = heightMm * PX_PER_MM - (mg.top + mg.bottom) * 96;
  const areaW = Math.max(...areas.map((a) => cx(a.e.c + 1) - cx(a.s.c)));
  const areaH = areas.reduce((n, a) => n + ry(a.e.r + 1) - ry(a.s.r), 0);
  if (areaW <= 0 || areaH <= 0) return [];
  let scale = (setup.scale || 100) / 100;
  if (setup.fitToPage) {
    const fw = setup.fitToWidth ?? 1;
    const fh = setup.fitToHeight ?? 1;
    scale = Math.min(1, fw > 0 ? (availW * fw) / areaW : 1, fh > 0 ? (availH * fh) / areaH : 1);
  } else if (scale === 1 && areaW > availW) {
    // 배율을 정해 두지 않은 넓은 표: 오른쪽 열이 다른 종이로 잘려 나가지 않게 폭에 맞춘다 (글자를 못 읽을 정도면 나눈다)
    const fit = availW / areaW;
    if (fit >= 0.45) scale = fit;
  }
  scale = Math.max(0.1, scale);

  // 5. 쪽 나누기
  const titles = setup.printTitlesRow?.replace(/\$/g, '').match(/(\d+):(\d+)/);
  const t0 = titles ? +titles[1] - 1 : 0;
  const t1 = titles ? Math.min(+titles[2], maxR + 1) : 0;
  const titleH = titles ? ry(t1) - ry(t0) : 0;
  const rowBreaks = new Set(setup.rowBreaks || []);
  type Region = { r0: number; r1: number; c0: number; c1: number; title: boolean };
  const regions: Region[] = [];
  for (const a of areas) {
    const shift = (set: Set<number>, by: number) => new Set([...set].map((n) => n - by));
    // 반복할 제목 행이 있으면 둘째 쪽부터 그만큼 덜 들어간다
    const capH = availH / scale;
    const useTitle = titleH > 0 && titleH < capH / 2;
    const rs = paginate(rowH.slice(a.s.r, a.e.r + 1), capH, shift(rowBreaks, a.s.r), useTitle ? capH - titleH : capH);
    const cs = paginate(colW.slice(a.s.c, a.e.c + 1), availW / scale);
    for (const [ca, cb] of cs) {
      for (const [ra, rb] of rs) {
        const g = { r0: ra + a.s.r, r1: rb + a.s.r, c0: ca + a.s.c, c1: cb + a.s.c };
        if (ry(g.r1) > ry(g.r0) && cx(g.c1) > cx(g.c0)) regions.push({ ...g, title: useTitle && g.r0 >= t1 });
      }
    }
  }

  const view = (g: { r0: number; r1: number; c0: number; c1: number }, left: number, top: number) => {
    // 바깥 테두리 선이 반쯤 잘리지 않게 사방 2px 여유를 둔다
    const w = cx(g.c1) - cx(g.c0) + 4;
    const h = ry(g.r1) - ry(g.r0) + 4;
    return `<div class="view" style="left:${left - 2 * scale}px;top:${top - 2 * scale}px;width:${w}px;height:${h}px;transform:scale(${scale})">` +
      `<div class="layer" style="left:${2 - cx(g.c0)}px;top:${2 - ry(g.r0)}px">${renderRegion(g.r0, g.r1, g.c0, g.c1)}</div></div>`;
  };
  return regions.map((g, i) => {
    const w = (cx(g.c1) - cx(g.c0)) * scale;
    const th = g.title ? titleH * scale : 0;
    const h = (ry(g.r1) - ry(g.r0)) * scale + th;
    const left = mg.left * 96 + (setup.horizontalCentered ? Math.max(0, (availW - w) / 2) : 0);
    const top = mg.top * 96 + (setup.verticalCentered ? Math.max(0, (availH - h) / 2) : 0);
    const info = { page: i + 1, pages: regions.length, sheet: sheetName, file: fileName, now };
    const strip = (code: string | undefined, css: string) =>
      code ? `<div class="hf" style="left:${mg.left * 96}px;right:${mg.right * 96}px;${css}">${headerFooterText(code, info).map((s) => `<span>${escapeHtml(s)}</span>`).join('')}</div>` : '';
    return {
      widthMm,
      heightMm,
      html:
        strip(setup.header, `top:${mg.header * 96}px`) +
        (g.title ? view({ r0: t0, r1: t1, c0: g.c0, c1: g.c1 }, left, top) : '') +
        view(g, left, top + th) +
        strip(setup.footer, `bottom:${mg.footer * 96}px`),
    };
  });
}

