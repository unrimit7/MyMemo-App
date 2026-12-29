// 삼성 인터넷의 '어둡게 보기'는 웹페이지가 요청해도(color-scheme: only light) 표를 까맣게 바꾼다.
// 캔버스에 그린 색은 바뀌지 않으므로, 엑셀 카드·크게 보기의 표를 같은 자리에 캔버스로 한 번 더 그려 위에 덮는다.
// 원래 표는 그대로 아래에 있어 스크롤·글자 선택·버튼은 전과 같이 동작한다.
const TILE = 512; // 배율 적용 전 px
const MAX_TILE_PX = 2048;

export const ignoresLightOptOut = () =>
  /SamsungBrowser/i.test(navigator.userAgent) || Boolean((window as any).__forceTableCanvas);

interface Rect { x: number; y: number; w: number; h: number }
const overlaps = (a: Rect, b: Rect) => a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
const isClear = (color: string) => !color || color === 'transparent' || /^rgba\(.*,\s*0\)$/.test(color);

/** 글자 노드를 화면에 보이는 줄 단위로 나눈다 */
function textLines(node: Text): { text: string; rect: DOMRect }[] {
  const range = node.ownerDocument.createRange();
  range.selectNodeContents(node);
  const rects = range.getClientRects();
  if (rects.length === 0) return [];
  if (rects.length === 1 && !node.data.includes('\n')) return [{ text: node.data, rect: rects[0] }];
  const lines: { text: string; rect: DOMRect }[] = [];
  let offset = 0;
  for (const ch of node.data) {
    range.setStart(node, offset);
    range.setEnd(node, offset + ch.length);
    offset += ch.length;
    const r = range.getClientRects()[0];
    if (!r || ch === '\n') continue;
    const last = lines[lines.length - 1];
    if (last && Math.abs(last.rect.top - r.top) < r.height / 2) last.text += ch;
    else if (r.width > 0) lines.push({ text: ch, rect: r });
  }
  return lines;
}

/** scroller 안의 content(배율이 걸리는 상자)에 들어 있는 표를 캔버스로 덮는다 */
export function coverTableWithCanvas(scroller: HTMLElement, getContent: () => HTMLElement | null): () => void {
  const doc = scroller.ownerDocument;
  const layer = doc.createElement('div');
  layer.dataset.tableCanvas = '';
  layer.setAttribute('aria-hidden', 'true');
  layer.style.cssText = 'position:absolute;left:0;top:0;width:100px;height:100px;overflow:visible;pointer-events:none;z-index:40';
  // 표 둘레의 빈 곳: 스크롤해도 늘 보이는 화면만큼 연한 바탕색을 깐다
  const backdrop = doc.createElement('div');
  backdrop.dataset.tableCanvas = '';
  backdrop.setAttribute('aria-hidden', 'true');
  backdrop.style.cssText = 'position:sticky;left:0;top:0;width:0;height:0;z-index:-1;pointer-events:none';
  const back = doc.createElement('canvas');
  back.width = back.height = 1;
  const bg = back.getContext('2d');
  if (bg) { bg.fillStyle = '#f8fafc'; bg.fillRect(0, 0, 1, 1); }
  backdrop.appendChild(back);
  scroller.insertBefore(backdrop, scroller.firstChild);
  scroller.style.isolation = 'isolate';
  const tiles = new Map<string, HTMLCanvasElement>();
  let table: HTMLTableElement | null = null;
  let frame = 0;
  let stale = true;
  let zoomTimer: ReturnType<typeof setTimeout> | undefined;

  // 브라우저 버전마다 css zoom 안의 좌표 단위가 달라서, 크기를 아는 layer를 기준으로 배율 적용 전 좌표로 바꾼다
  const measure = () => {
    const o = layer.getBoundingClientRect();
    const k = o.width / 100 || 1;
    return (r: DOMRect): Rect => ({ x: (r.left - o.left) / k, y: (r.top - o.top) / k, w: r.width / k, h: r.height / k });
  };

  const paint = (canvas: HTMLCanvasElement, area: Rect, scale: number, toLocal: (r: DOMRect) => Rect) => {
    const g = canvas.getContext('2d');
    if (!g || !table) return;
    g.setTransform(scale, 0, 0, scale, -area.x * scale, -area.y * scale);
    g.clearRect(area.x, area.y, area.w, area.h);
    const whole = toLocal(table.getBoundingClientRect());
    g.fillStyle = '#ffffff';
    g.fillRect(whole.x, whole.y, whole.w, whole.h);

    const cells: { el: HTMLElement; box: Rect; style: CSSStyleDeclaration }[] = [];
    for (const row of table.rows) {
      const rowBox = toLocal(row.getBoundingClientRect());
      if (rowBox.y > area.y + area.h) break;
      for (const el of row.cells) {
        const box = toLocal(el.getBoundingClientRect());
        // 넘친 글자가 옆 칸까지 이어질 수 있어 가로는 줄 전체를 본다
        if (box.w > 0 && box.y < area.y + area.h && box.y + box.h > area.y) cells.push({ el, box, style: getComputedStyle(el) });
      }
    }
    for (const { box, style } of cells) {
      if (!overlaps(box, area) || isClear(style.backgroundColor)) continue;
      g.fillStyle = style.backgroundColor;
      g.fillRect(box.x, box.y, box.w, box.h);
    }
    // 이웃한 칸이 같은 선을 공유하므로 굵고 진한 선을 나중에 그려 연한 격자선에 덮이지 않게 한다
    const strokes: { weight: number; draw: () => void }[] = [];
    for (const { box, style } of cells) {
      const side = (name: 'Top' | 'Right' | 'Bottom' | 'Left', x1: number, y1: number, x2: number, y2: number) => {
        const kind = style[`border${name}Style`];
        const width = parseFloat(style[`border${name}Width`]);
        const color = style[`border${name}Color`];
        if (!width || kind === 'none' || kind === 'hidden' || isClear(color)) return;
        const [red = 0, green = 0, blue = 0] = (color.match(/[\d.]+/g) || []).map(Number);
        const dash = kind === 'dashed' ? [3 * width, 2 * width] : kind === 'dotted' ? [width, width] : [];
        const line = (shift: number, w: number) => {
          g.lineWidth = w;
          g.beginPath();
          const vertical = x1 === x2;
          g.moveTo(x1 + (vertical ? shift : 0), y1 + (vertical ? 0 : shift));
          g.lineTo(x2 + (vertical ? shift : 0), y2 + (vertical ? 0 : shift));
          g.stroke();
        };
        strokes.push({
          weight: width * 1000 - (red + green + blue),
          draw: () => {
            g.strokeStyle = color;
            g.setLineDash(dash);
            if (kind === 'double' && width >= 3) { line(-width / 3, width / 3); line(width / 3, width / 3); }
            else line(0, width);
          },
        });
      };
      const { x, y, w, h } = box;
      side('Top', x, y, x + w, y);
      side('Bottom', x, y + h, x + w, y + h);
      side('Left', x, y, x, y + h);
      side('Right', x + w, y, x + w, y + h);
    }
    strokes.sort((a, b) => a.weight - b.weight).forEach((s) => s.draw());
    g.setLineDash([]);
    g.textBaseline = 'alphabetic';
    for (const { el, box, style } of cells) {
      g.save();
      if (style.overflowX !== 'visible') {
        g.beginPath();
        g.rect(box.x, box.y, box.w, box.h);
        g.clip();
      }
      const walker = doc.createTreeWalker(el, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
        if (!node.data.trim()) continue;
        const s = getComputedStyle(node.parentElement!);
        g.font = `${s.fontStyle} ${s.fontWeight} ${s.fontSize} ${s.fontFamily}`;
        g.fillStyle = s.color;
        for (const { text, rect } of textLines(node)) {
          const r = toLocal(rect);
          if (!overlaps(r, area)) continue;
          const m = g.measureText(text);
          const extra = r.h - (m.fontBoundingBoxAscent + m.fontBoundingBoxDescent);
          const base = r.y + extra / 2 + m.fontBoundingBoxAscent;
          g.fillText(text, r.x, base);
          if (/underline|line-through/.test(s.textDecorationLine)) {
            const size = parseFloat(s.fontSize);
            const at = s.textDecorationLine.includes('line-through') ? base - size * 0.3 : base + size * 0.12;
            g.fillRect(r.x, at, m.width, Math.max(1, size / 16));
          }
        }
      }
      g.restore();
    }
    for (const { el } of cells) {
      el.querySelectorAll('img').forEach((img) => {
        const r = toLocal(img.getBoundingClientRect());
        if (img.complete && img.naturalWidth && overlaps(r, area)) g.drawImage(img, r.x, r.y, r.w, r.h);
      });
    }
  };

  const clearTiles = () => { tiles.forEach((t) => t.remove()); tiles.clear(); };

  const update = () => {
    frame = 0;
    const pad = getComputedStyle(scroller);
    back.style.cssText = `position:absolute;max-width:none;left:-${pad.paddingLeft};top:-${pad.paddingTop};width:${scroller.clientWidth}px;height:${scroller.clientHeight}px`;
    if (zoomTimer) return; // 확대/축소 중에는 그려 둔 그림을 늘여 보이고, 멈춘 뒤에 또렷하게 다시 그린다
    const content = getContent();
    table = content?.querySelector('table') ?? null;
    if (!content || !table) { clearTiles(); layer.remove(); return; }
    if (layer.parentElement !== content) {
      if (getComputedStyle(content).position === 'static') content.style.position = 'relative';
      content.appendChild(layer);
      resize.disconnect();
      resize.observe(scroller);
      resize.observe(table);
    }
    const toLocal = measure();
    const whole = toLocal(table.getBoundingClientRect());
    const seen = toLocal(scroller.getBoundingClientRect());
    if (!whole.w || !seen.w) return;
    const zoom = scroller.getBoundingClientRect().width / seen.w;
    const scale = Math.min(MAX_TILE_PX / TILE, Math.max(1, zoom) * (window.devicePixelRatio || 1));
    // 축소하면 한 화면에 들어오는 표가 넓어지므로 칸도 크게 나눈다
    const size = TILE * Math.max(1, Math.ceil(0.75 / zoom));
    const tileScale = Math.min(scale, MAX_TILE_PX / size);
    const keep = new Set<string>();
    const margin = size / 2;
    const x1 = Math.max(0, Math.floor((seen.x - margin - whole.x) / size));
    const y1 = Math.max(0, Math.floor((seen.y - margin - whole.y) / size));
    const x2 = Math.min(Math.ceil(whole.w / size), Math.ceil((seen.x + seen.w + margin - whole.x) / size));
    const y2 = Math.min(Math.ceil(whole.h / size), Math.ceil((seen.y + seen.h + margin - whole.y) / size));
    for (let ty = y1; ty < y2; ty++) {
      for (let tx = x1; tx < x2; tx++) {
        const key = `${tx},${ty},${size},${tileScale.toFixed(2)}`;
        keep.add(key);
        let tile = tiles.get(key);
        if (tile && !stale) continue;
        const area = { x: whole.x + tx * size, y: whole.y + ty * size, w: Math.min(size, whole.w - tx * size + 1), h: Math.min(size, whole.h - ty * size + 1) };
        const w = Math.max(1, Math.ceil(area.w * tileScale));
        const h = Math.max(1, Math.ceil(area.h * tileScale));
        if (!tile) {
          tile = doc.createElement('canvas');
          tiles.set(key, tile);
          layer.appendChild(tile);
        }
        tile.width = w;
        tile.height = h;
        tile.style.cssText = `position:absolute;left:${area.x}px;top:${area.y}px;width:${w / tileScale}px;height:${h / tileScale}px;max-width:none`;
        paint(tile, area, tileScale, toLocal);
      }
    }
    tiles.forEach((t, key) => { if (!keep.has(key)) { t.remove(); tiles.delete(key); } });
    stale = false;
  };
  const schedule = () => { if (!frame) frame = requestAnimationFrame(update); };
  const refresh = () => { stale = true; schedule(); };

  const zooming = () => {
    clearTimeout(zoomTimer);
    zoomTimer = setTimeout(() => { zoomTimer = undefined; refresh(); }, 150);
  };

  const resize = new ResizeObserver(refresh);
  const mutation = new MutationObserver((records) => {
    const content = getContent();
    if (records.some((r) => r.target === content && r.type === 'attributes')) zooming();
    if (records.some((r) => !layer.contains(r.target) && !backdrop.contains(r.target) && ![...r.addedNodes, ...r.removedNodes].some((n) => n === layer || n === backdrop))) refresh();
  });
  mutation.observe(scroller, { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ['style', 'class', 'src'] });
  scroller.addEventListener('scroll', schedule, { passive: true });
  scroller.addEventListener('load', refresh, true); // 그림이 늦게 뜰 때
  doc.fonts?.addEventListener?.('loadingdone', refresh);
  resize.observe(scroller);
  schedule();

  return () => {
    cancelAnimationFrame(frame);
    clearTimeout(zoomTimer);
    resize.disconnect();
    mutation.disconnect();
    scroller.removeEventListener('scroll', schedule);
    scroller.removeEventListener('load', refresh, true);
    doc.fonts?.removeEventListener?.('loadingdone', refresh);
    clearTiles();
    layer.remove();
    backdrop.remove();
  };
}
