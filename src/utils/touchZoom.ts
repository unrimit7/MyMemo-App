// 휴대폰 터치 확대/축소 공용 도구: 배율 표시, 표 보기 화면(스크롤 영역)의 두 손가락 확대·이동
import { coverTableWithCanvas, ignoresLightOptOut } from './tableCanvasPaint';

export const TOUCH_ZOOM_MIN = 0.2;
export const TOUCH_ZOOM_MAX = 4;

export const clampTouchZoom = (z: number, min = TOUCH_ZOOM_MIN, max = TOUCH_ZOOM_MAX) => Math.min(max, Math.max(min, z));

/** 확대/축소하는 동안 화면 가운데 잠깐 보이는 배율 표시 */
export function createZoomBadge(host: HTMLElement) {
  let el: HTMLElement | null = null;
  let timer: ReturnType<typeof setTimeout> | undefined;
  const remove = () => { clearTimeout(timer); el?.remove(); el = null; };
  return {
    show(zoom: number) {
      if (!el) {
        el = host.ownerDocument.createElement('div');
        el.dataset.testid = 'touch-zoom-badge';
        el.style.cssText = 'position:fixed;transform:translate(-50%,-50%);z-index:90;padding:6px 14px;border-radius:999px;background:rgba(15,23,42,.8);color:#fff;font:700 14px sans-serif;pointer-events:none';
        host.ownerDocument.body.appendChild(el);
      }
      const r = host.getBoundingClientRect();
      el.style.left = `${r.left + r.width / 2}px`;
      el.style.top = `${Math.max(40, r.top + 60)}px`;
      el.textContent = `${Math.round(zoom * 100)}%`;
      clearTimeout(timer);
      timer = setTimeout(remove, 700);
    },
    remove,
  };
}

interface PinchZoomOptions {
  /** 배율(css zoom)을 적용할 내용 요소 */
  getContent: () => HTMLElement | null;
  /** 손가락을 뗐을 때 최종 배율 */
  onEnd?: (zoom: number) => void;
}

/**
 * 스크롤 영역에 두 손가락 확대/축소·이동을 붙인다. 한 손가락 스크롤은 브라우저 기본 동작을 그대로 쓴다.
 * 큰 표를 움직일 때마다 React로 다시 그리지 않도록, 손가락이 움직이는 동안은 배율만 직접 바꾼다.
 */
export function attachPinchZoom(scroller: HTMLElement, { getContent, onEnd }: PinchZoomOptions): () => void {
  const badge = createZoomBadge(scroller);
  const prevTouchAction = scroller.style.touchAction;
  scroller.style.touchAction = 'pan-x pan-y';
  let last: { dist: number; x: number; y: number } | null = null;
  let zoom = 1;

  const read = (e: TouchEvent) => {
    const [a, b] = [e.touches[0], e.touches[1]];
    const r = scroller.getBoundingClientRect();
    return {
      dist: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY) || 1,
      x: (a.clientX + b.clientX) / 2 - r.left,
      y: (a.clientY + b.clientY) / 2 - r.top,
    };
  };
  const start = (e: TouchEvent) => {
    if (e.touches.length !== 2) return;
    const content = getContent();
    if (!content) return;
    zoom = Number(content.style.zoom) || 1;
    last = read(e);
    if (e.cancelable) e.preventDefault();
  };
  const move = (e: TouchEvent) => {
    const content = getContent();
    if (!last || !content || e.touches.length < 2) return;
    if (e.cancelable) e.preventDefault();
    const now = read(e);
    const next = clampTouchZoom(zoom * (now.dist / last.dist));
    const box = scroller.getBoundingClientRect();
    // 손가락 가운데에 있던 내용이 새 손가락 가운데로 오도록 스크롤을 맞춘다
    const before = content.getBoundingClientRect();
    const ux = (last.x + box.left - before.left) / zoom;
    const uy = (last.y + box.top - before.top) / zoom;
    content.style.zoom = String(next);
    const after = content.getBoundingClientRect();
    scroller.scrollLeft += after.left + ux * next - (now.x + box.left);
    scroller.scrollTop += after.top + uy * next - (now.y + box.top);
    zoom = next;
    last = now;
    badge.show(zoom);
  };
  const end = (e: TouchEvent) => {
    if (!last || e.touches.length >= 2) return;
    last = null;
    onEnd?.(zoom);
  };
  scroller.addEventListener('touchstart', start, { passive: false });
  scroller.addEventListener('touchmove', move, { passive: false });
  scroller.addEventListener('touchend', end);
  scroller.addEventListener('touchcancel', end);
  return () => {
    scroller.removeEventListener('touchstart', start);
    scroller.removeEventListener('touchmove', move);
    scroller.removeEventListener('touchend', end);
    scroller.removeEventListener('touchcancel', end);
    scroller.style.touchAction = prevTouchAction;
    badge.remove();
  };
}

const pinchCards = new WeakSet<HTMLElement>();
/** 메모 안 엑셀 카드의 표에 두 손가락 확대/축소와 어둡게 보기 대응을 붙인다 (이미 붙은 카드는 건너뜀) */
export function attachExcelCardPinch(root: HTMLElement) {
  root.querySelectorAll<HTMLElement>('.excel-inline-grid').forEach((grid) => {
    if (pinchCards.has(grid)) return;
    pinchCards.add(grid);
    const getContent = () => grid.querySelector<HTMLElement>('table')?.parentElement ?? null;
    attachPinchZoom(grid, { getContent });
    if (ignoresLightOptOut()) coverTableWithCanvas(grid, getContent);
  });
}
