// 엑셀 편집기(Univer) 휴대폰 터치 조작
// - 한 손가락: 톡 = 셀 선택, 두 번 톡 = 입력, 밀기 = 화면 이동, 길게 누른 뒤 끌기 = 범위 선택
// - 선택 모서리의 파란 점 끌기 = 범위 늘리기/줄이기
// - 두 손가락: 벌리기/좁히기 = 확대/축소, 같이 밀기 = 화면 이동
// Univer PC용 화면은 터치 끌기를 모두 '범위 선택'으로 처리하므로, 손가락 입력만 먼저 받아서 나눠 처리한다. 마우스·펜은 그대로 둔다.
import { IRenderManagerService } from '@univerjs/engine-render';
import { clampTouchZoom, createZoomBadge } from './touchZoom';

const MOVE_SLOP = 10; // 이만큼 움직이기 전에는 '톡'으로 본다
const LONG_PRESS_MS = 400;
const DOUBLE_TAP_MS = 350;
const HANDLE_RADIUS = 24;
const EDGE = 28; // 범위 선택 중 가장자리 자동 스크롤 폭
const SYNTHETIC = '__mymemoTouch';

interface Point { x: number; y: number }
interface Cell { row: number; col: number }
interface Box { r1: number; c1: number; r2: number; c2: number }

const hit = (a: Point, b: Point, d: number) => Math.hypot(a.x - b.x, a.y - b.y) <= d;

/** 병합 칸이 일부만 걸리면 병합 전체가 들어가도록 범위를 넓힌다 */
export function expandToMerges(box: Box, merges: Box[]): Box {
  const out = { ...box };
  for (let changed = true; changed;) {
    changed = false;
    for (const m of merges) {
      if (m.r1 > out.r2 || m.r2 < out.r1 || m.c1 > out.c2 || m.c2 < out.c1) continue;
      if (m.r1 >= out.r1 && m.r2 <= out.r2 && m.c1 >= out.c1 && m.c2 <= out.c2) continue;
      out.r1 = Math.min(out.r1, m.r1); out.r2 = Math.max(out.r2, m.r2);
      out.c1 = Math.min(out.c1, m.c1); out.c2 = Math.max(out.c2, m.c2);
      changed = true;
    }
  }
  return out;
}

export function attachExcelTouchGestures(host: HTMLElement, univer: any, api: any): () => void {
  const renders: any = univer.__getInjector().get(IRenderManagerService);
  const badge = createZoomBadge(host);
  const points = new Map<number, Point>();
  let canvas: HTMLCanvasElement | null = null;
  let mode: 'idle' | 'pending' | 'pan' | 'select' | 'pinch' = 'idle';
  let startPoint: Point = { x: 0, y: 0 };
  let last: { dist: number; x: number; y: number } | null = null;
  let anchor: Cell | null = null;
  let focusPoint: Point | null = null;
  let longPress: ReturnType<typeof setTimeout> | undefined;
  let lastTap = { time: 0, x: 0, y: 0 };
  let velocity: Point = { x: 0, y: 0 };
  let lastMoveTime = 0;
  let frame = 0; // 관성 스크롤 / 가장자리 자동 스크롤
  let touchUsed = false;
  let native: PointerEvent | null = null; // Univer에 맡긴 손가락의 마지막 이벤트

  const sheetView = () => {
    const wb = api.getActiveWorkbook?.();
    const ws = wb?.getActiveSheet?.();
    const scene = wb && renders.getRenderUnitById(wb.getId())?.scene;
    const viewport = scene?.getViewport('viewMain');
    const skeleton = ws?.getSkeleton?.();
    if (!viewport || !skeleton) return null;
    return {
      wb, ws, scene, viewport, skeleton,
      zoom: ws.getZoom() || 1,
      sx: viewport.viewportScrollX || 0,
      sy: viewport.viewportScrollY || 0,
      headerW: skeleton.rowHeaderWidthAndMarginLeft as number,
      headerH: skeleton.columnHeaderHeightAndMarginTop as number,
    };
  };

  const local = (e: { clientX: number; clientY: number }): Point => {
    const r = canvas!.getBoundingClientRect();
    return { x: e.clientX - r.left, y: e.clientY - r.top };
  };

  // 화면을 표 좌표만큼 민다
  const scrollBy = (dx: number, dy: number) => {
    const v = sheetView();
    if (!v) return false;
    const x = Math.max(0, v.sx + dx);
    const y = Math.max(0, v.sy + dy);
    const at = v.skeleton.getOffsetRelativeToRowCol(x, y);
    api.syncExecuteCommand('sheet.command.scroll-view', {
      sheetViewStartRow: at.row, sheetViewStartColumn: at.column, offsetX: at.columnOffset, offsetY: at.rowOffset,
    });
    const after = sheetView();
    return Boolean(after && (after.sx !== v.sx || after.sy !== v.sy));
  };

  // 틀 고정된 줄은 스크롤되지 않는다
  const freeze = (ws: any) => {
    const f = ws.getFreeze?.() || {};
    return { rows: f.ySplit > 0 ? f.startRow : 0, cols: f.xSplit > 0 ? f.startColumn : 0 };
  };

  const cellAt = (p: Point): Cell | null => {
    const v = sheetView();
    if (!v) return null;
    const f = freeze(v.ws);
    const x = p.x / v.zoom - v.headerW;
    const y = p.y / v.zoom - v.headerH;
    const fixed = v.skeleton.getOffsetRelativeToRowCol(Math.max(0, x), Math.max(0, y));
    const moved = v.skeleton.getOffsetRelativeToRowCol(Math.max(0, x + v.sx), Math.max(0, y + v.sy));
    return { row: fixed.row < f.rows ? fixed.row : moved.row, col: fixed.column < f.cols ? fixed.column : moved.column };
  };

  const currentBox = (): Box | null => {
    const r = api.getActiveWorkbook?.()?.getActiveRange?.()?.getRange?.();
    if (!r || [r.startRow, r.startColumn, r.endRow, r.endColumn].some((n: number) => !Number.isFinite(n))) return null;
    return { r1: r.startRow, c1: r.startColumn, r2: r.endRow, c2: r.endColumn };
  };

  // ── 선택 모서리 점 ──
  let dots: HTMLElement[] = [];
  const makeDots = () => {
    const parent = canvas?.parentElement;
    if (!parent || dots[0]?.parentElement === parent) return;
    dots.forEach((d) => d.remove());
    dots = ['start', 'end'].map((name) => {
      const d = host.ownerDocument.createElement('div');
      d.dataset.testid = `excel-touch-handle-${name}`;
      d.style.cssText = 'position:absolute;width:14px;height:14px;margin:-7px 0 0 -7px;border-radius:50%;background:#2563eb;border:2px solid #fff;box-sizing:border-box;box-shadow:0 1px 3px rgba(0,0,0,.4);pointer-events:none;display:none;z-index:2';
      parent.appendChild(d);
      return d;
    });
  };
  const corners = (): { start: Point | null; end: Point | null } => {
    const none = { start: null, end: null };
    const v = sheetView();
    const box = currentBox();
    if (!v || !box || !canvas || v.wb.isCellEditing?.()) return none;
    const f = freeze(v.ws);
    const a = v.skeleton.getCellWithCoordByIndex(box.r1, box.c1);
    const b = v.skeleton.getCellWithCoordByIndex(box.r2, box.c2);
    const place = (x: number, y: number, row: number, col: number): Point | null => {
      const p = { x: (x - (col < f.cols ? 0 : v.sx)) * v.zoom, y: (y - (row < f.rows ? 0 : v.sy)) * v.zoom };
      const inside = p.x >= v.headerW * v.zoom - 1 && p.y >= v.headerH * v.zoom - 1 && p.x <= canvas!.clientWidth && p.y <= canvas!.clientHeight;
      return inside ? p : null;
    };
    const start = a.mergeInfo ?? a;
    const end = b.mergeInfo ?? b;
    return { start: place(start.startX, start.startY, box.r1, box.c1), end: place(end.endX, end.endY, box.r2, box.c2) };
  };
  let dotsQueued = 0;
  const updateDots = () => {
    if (!touchUsed || dotsQueued) return;
    dotsQueued = requestAnimationFrame(() => {
      dotsQueued = 0;
      try {
        makeDots();
        const c = corners();
        [c.start, c.end].forEach((p, i) => {
          const d = dots[i];
          if (!d) return;
          d.style.display = p ? 'block' : 'none';
          if (p) { d.style.left = `${canvas!.offsetLeft + p.x}px`; d.style.top = `${canvas!.offsetTop + p.y}px`; }
        });
      } catch { /* 시트 전환·종료 중 */ }
    });
  };

  // ── 범위 선택 ──
  const mergesOf = (ws: any): Box[] => (ws.getMergedRanges?.() || []).map((m: any) => {
    const r = m.getRange();
    return { r1: r.startRow, c1: r.startColumn, r2: r.endRow, c2: r.endColumn };
  });
  const selectTo = (p: Point) => {
    const v = sheetView();
    const to = cellAt(p);
    if (!v || !to || !anchor) return;
    const box = expandToMerges({
      r1: Math.min(anchor.row, to.row), r2: Math.max(anchor.row, to.row),
      c1: Math.min(anchor.col, to.col), c2: Math.max(anchor.col, to.col),
    }, mergesOf(v.ws));
    const now = currentBox();
    if (now && now.r1 === box.r1 && now.r2 === box.r2 && now.c1 === box.c1 && now.c2 === box.c2) return;
    v.ws.getRange(box.r1, box.c1, box.r2 - box.r1 + 1, box.c2 - box.c1 + 1).activate();
  };
  const edgeScroll = () => {
    frame = 0;
    if (mode !== 'select' || !focusPoint || !canvas) return;
    const v = sheetView();
    if (!v) return;
    const push = (pos: number, lo: number, hiEdge: number) => (pos < lo + EDGE ? -6 : pos > hiEdge - EDGE ? 6 : 0);
    const dx = push(focusPoint.x, v.headerW * v.zoom, canvas.clientWidth);
    const dy = push(focusPoint.y, v.headerH * v.zoom, canvas.clientHeight);
    if ((dx || dy) && scrollBy(dx / v.zoom, dy / v.zoom)) selectTo(focusPoint);
    frame = requestAnimationFrame(edgeScroll);
  };
  const beginSelect = (from: Cell, p: Point) => {
    mode = 'select';
    anchor = from;
    focusPoint = p;
    selectTo(p);
    cancelAnimationFrame(frame);
    // 손가락을 움직인 뒤에만 가장자리 자동 스크롤을 한다 (가장자리 칸을 길게 누르기만 해도 밀리지 않게)
    frame = 0;
  };

  // ── 화면 키보드 ── 셀을 고를 때마다 키보드가 올라오지 않게 하고, 입력을 시작할 때만 띄운다
  const cellInput = () => host.ownerDocument.getElementById('__editor___INTERNAL_EDITOR__DOCS_NORMAL');
  const setKeyboard = (on: boolean) => {
    const el = cellInput();
    if (!el) return;
    if (!on) { el.setAttribute('inputmode', 'none'); return; }
    if (el.getAttribute('inputmode') !== 'none') return;
    el.removeAttribute('inputmode');
    // 이미 포커스된 채로는 휴대폰이 키보드를 다시 띄우지 않는다
    if (host.ownerDocument.activeElement === el) { el.blur(); el.focus({ preventScroll: true }); }
  };

  // ── Univer에 '누르고 뗌' 전달 ──
  const replay = (type: string, e: PointerEvent) => {
    const ev = new PointerEvent(type, {
      bubbles: true, cancelable: true, composed: true, pointerId: e.pointerId, pointerType: 'touch', isPrimary: true,
      clientX: e.clientX, clientY: e.clientY, screenX: e.screenX, screenY: e.screenY,
      button: 0, buttons: type === 'pointerdown' ? 1 : 0,
    });
    (ev as any)[SYNTHETIC] = true;
    // 브라우저에 따라 코드로 만든 이벤트의 offsetX/Y가 0이라, Univer가 항상 맨 왼쪽 위(A1)를 누른 것으로 안다
    const p = local(e);
    Object.defineProperty(ev, 'offsetX', { value: p.x });
    Object.defineProperty(ev, 'offsetY', { value: p.y });
    canvas!.dispatchEvent(ev);
  };
  // 휴대폰마다 터치 뒤에 따라오는 이벤트가 달라서, 누른 칸이 정말 선택됐는지 확인하고 아니면 직접 선택한다
  let tapCheck: ReturnType<typeof setTimeout> | undefined;
  const ensureSelected = (cell: Cell | null) => {
    const v = sheetView();
    if (!v || !cell || mode !== 'idle' || v.wb.isCellEditing?.() || v.scene.getTransformer?.()?.getSelectedObjectMap?.()?.size) return;
    const now = currentBox();
    const want = expandToMerges({ r1: cell.row, c1: cell.col, r2: cell.row, c2: cell.col }, mergesOf(v.ws));
    if (now && now.r1 === want.r1 && now.c1 === want.c1 && now.r2 === want.r2 && now.c2 === want.c2) return;
    v.ws.getRange(want.r1, want.c1, want.r2 - want.r1 + 1, want.c2 - want.c1 + 1).activate();
  };
  const tap = (e: PointerEvent, p: Point) => {
    const isDouble = e.timeStamp - lastTap.time < DOUBLE_TAP_MS && hit(p, lastTap, 24);
    lastTap = isDouble ? { time: 0, x: 0, y: 0 } : { time: e.timeStamp, ...p };
    if (!isDouble) setKeyboard(false);
    const cell = cellAt(p);
    replay('pointerdown', e);
    replay('pointerup', e);
    if (isDouble) {
      const wb = api.getActiveWorkbook?.();
      if (wb && !wb.isCellEditing?.()) wb.startEditing?.();
      if (wb?.isCellEditing?.()) setKeyboard(true);
    } else {
      ensureSelected(cell);
      clearTimeout(tapCheck);
      tapCheck = setTimeout(() => ensureSelected(cell), 150);
    }
    updateDots();
  };

  // ── 관성 ──
  const stopFrame = () => { cancelAnimationFrame(frame); frame = 0; };
  const startInertia = () => {
    let prev = performance.now();
    const step = (time: number) => {
      const dt = Math.min(32, Math.max(1, time - prev));
      prev = time;
      const v = sheetView();
      const speed = Math.hypot(velocity.x, velocity.y);
      if (!v || speed < 0.03 || !scrollBy((-velocity.x * dt) / v.zoom, (-velocity.y * dt) / v.zoom)) { frame = 0; return; }
      const k = Math.pow(0.996, dt);
      velocity = { x: velocity.x * k, y: velocity.y * k };
      frame = requestAnimationFrame(step);
    };
    frame = requestAnimationFrame(step);
  };

  const pinchState = () => {
    const [a, b] = [...points.values()];
    return { dist: Math.hypot(a.x - b.x, a.y - b.y) || 1, x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 };
  };

  // 그림이 선택돼 있고 그 위(또는 크기 조절 점)를 누르면 Univer가 그림을 옮기게 둔다. 줄·칸 머리글도 원래 동작 그대로.
  const leaveToUniver = (p: Point) => {
    const v = sheetView();
    if (!v) return true;
    if (p.x < v.headerW * v.zoom || p.y < v.headerH * v.zoom) return true;
    const selected = v.scene.getTransformer?.()?.getSelectedObjectMap?.();
    if (!selected?.size) return false;
    const f = freeze(v.ws);
    const at = cellAt(p);
    const x = p.x / v.zoom + (at && at.col < f.cols ? 0 : v.sx);
    const y = p.y / v.zoom + (at && at.row < f.rows ? 0 : v.sy);
    const pad = 16 / v.zoom;
    return [...selected.values()].some((o: any) => x >= o.left - pad && x <= o.left + o.width + pad && y >= o.top - pad && y <= o.top + o.height + pad);
  };

  const consume = (e: Event) => { e.preventDefault(); e.stopImmediatePropagation(); };

  const onDown = (e: PointerEvent) => {
    if ((e as any)[SYNTHETIC] || e.pointerType !== 'touch') return;
    const target = e.target as HTMLElement;
    if (!(target instanceof HTMLCanvasElement) || !target.id.startsWith('univer-sheet-main-canvas')) return;
    canvas = target;
    touchUsed = true;
    clearTimeout(tapCheck);
    stopFrame();
    const p = local(e);
    if (points.size === 0) {
      setKeyboard(Boolean(api.getActiveWorkbook?.()?.isCellEditing?.()));
      if (native) {
        // 머리글·그림을 누르고 있던 손가락에 하나가 더해지면 Univer 쪽 동작을 끝내고 두 손가락 조작으로 넘어간다
        const first = native;
        native = null;
        replay('pointerup', first);
        points.set(first.pointerId, local(first));
      } else if (leaveToUniver(p)) {
        mode = 'idle';
        native = e;
        return;
      }
    } else if (points.size >= 2) {
      consume(e);
      return;
    }
    consume(e);
    try { canvas.setPointerCapture(e.pointerId); } catch { /* 이미 떨어진 손가락 */ }
    points.set(e.pointerId, p);
    clearTimeout(longPress);
    if (points.size === 2) {
      mode = 'pinch';
      last = pinchState();
      return;
    }
    mode = 'pending';
    startPoint = p;
    velocity = { x: 0, y: 0 };
    lastMoveTime = e.timeStamp;
    longPress = setTimeout(() => {
      if (mode !== 'pending') return;
      const cell = cellAt(startPoint);
      if (!cell || api.getActiveWorkbook?.()?.isCellEditing?.()) return;
      navigator.vibrate?.(15);
      beginSelect(cell, startPoint);
    }, LONG_PRESS_MS);
  };

  const onMove = (e: PointerEvent) => {
    if ((e as any)[SYNTHETIC]) return;
    if (native?.pointerId === e.pointerId) native = e;
    const prev = points.get(e.pointerId);
    if (!prev) return;
    consume(e);
    const p = local(e);
    points.set(e.pointerId, p);
    if (mode === 'pinch' && points.size === 2 && last) {
      const v = sheetView();
      if (!v) return;
      const now = pinchState();
      // 입력 중에는 Univer가 배율을 바꾸지 않으므로 이동만 한다
      if (!v.wb.isCellEditing?.()) {
        v.ws.zoom(clampTouchZoom(v.zoom * (now.dist / last.dist)));
        badge.show(v.ws.getZoom());
      }
      const z = v.ws.getZoom() || v.zoom;
      scrollBy(v.sx - (sheetView()?.sx ?? v.sx) + last.x / v.zoom - now.x / z, v.sy - (sheetView()?.sy ?? v.sy) + last.y / v.zoom - now.y / z);
      last = now;
      return;
    }
    if (mode === 'pending') {
      if (hit(p, startPoint, MOVE_SLOP)) return;
      clearTimeout(longPress);
      const c = corners();
      const box = currentBox();
      const dStart = c.start ? Math.hypot(c.start.x - startPoint.x, c.start.y - startPoint.y) : Infinity;
      const dEnd = c.end ? Math.hypot(c.end.x - startPoint.x, c.end.y - startPoint.y) : Infinity;
      if (box && Math.min(dStart, dEnd) <= HANDLE_RADIUS) {
        beginSelect(dEnd <= dStart ? { row: box.r1, col: box.c1 } : { row: box.r2, col: box.c2 }, p);
      } else {
        mode = 'pan';
        const v = sheetView();
        if (v) scrollBy((startPoint.x - p.x) / v.zoom, (startPoint.y - p.y) / v.zoom);
        lastMoveTime = e.timeStamp;
        return;
      }
    }
    if (mode === 'pan') {
      const v = sheetView();
      if (v) scrollBy((prev.x - p.x) / v.zoom, (prev.y - p.y) / v.zoom);
      const dt = Math.max(1, e.timeStamp - lastMoveTime);
      velocity = { x: velocity.x * 0.5 + ((p.x - prev.x) / dt) * 0.5, y: velocity.y * 0.5 + ((p.y - prev.y) / dt) * 0.5 };
      lastMoveTime = e.timeStamp;
    } else if (mode === 'select') {
      focusPoint = p;
      selectTo(p);
      if (!frame) frame = requestAnimationFrame(edgeScroll);
    }
  };

  const onEnd = (e: PointerEvent) => {
    if ((e as any)[SYNTHETIC]) return;
    if (native?.pointerId === e.pointerId) native = null;
    if (!points.has(e.pointerId)) return;
    consume(e);
    const p = local(e);
    points.delete(e.pointerId);
    clearTimeout(longPress);
    if (mode === 'pinch') {
      // 두 손가락을 완전히 뗄 때까지는 남은 한 손가락이 셀을 고르거나 밀지 않게 한다
      if (points.size === 0) mode = 'idle';
      last = null;
      return;
    }
    const was = mode;
    mode = 'idle';
    if (was === 'select') stopFrame();
    if (e.type === 'pointercancel') return;
    if (was === 'pending') tap(e, p);
    else if (was === 'pan' && e.timeStamp - lastMoveTime < 60) startInertia();
  };

  const onCommand = api.addEvent?.(api.Event.CommandExecuted, () => updateDots());
  const doc = host.ownerDocument;
  doc.addEventListener('pointerdown', onDown, true);
  doc.addEventListener('pointermove', onMove, true);
  doc.addEventListener('pointerup', onEnd, true);
  doc.addEventListener('pointercancel', onEnd, true);

  return () => {
    doc.removeEventListener('pointerdown', onDown, true);
    doc.removeEventListener('pointermove', onMove, true);
    doc.removeEventListener('pointerup', onEnd, true);
    doc.removeEventListener('pointercancel', onEnd, true);
    clearTimeout(longPress);
    clearTimeout(tapCheck);
    stopFrame();
    cancelAnimationFrame(dotsQueued);
    onCommand?.dispose?.();
    dots.forEach((d) => d.remove());
    badge.remove();
  };
}
