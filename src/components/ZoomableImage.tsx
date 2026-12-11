// 이미지 확대 창 본체: 휠·버튼·두 번 클릭·핀치로 확대하고 끌어서 이동한다
import React, { useCallback, useEffect, useRef, useState } from 'react';
import { ZoomIn, ZoomOut, Maximize2 } from 'lucide-react';
import { clampZoom } from '../hooks/useCtrlWheelZoom';

const MIN_ZOOM = 1; // 1 = 창에 맞춤
const MAX_ZOOM = 8;

interface View { z: number; x: number; y: number }
const FIT: View = { z: 1, x: 0, y: 0 };

interface ZoomableImageProps {
  src: string;
  alt: string;
  /** 이미지 바깥 빈 곳을 (끌지 않고) 눌렀을 때 */
  onBackgroundClick?: () => void;
}

export const ZoomableImage: React.FC<ZoomableImageProps> = ({ src, alt, onBackgroundClick }) => {
  const boxRef = useRef<HTMLDivElement>(null);
  const imgRef = useRef<HTMLImageElement>(null);
  const [view, setViewState] = useState<View>(FIT);
  const viewRef = useRef<View>(FIT);
  const [gesturing, setGesturing] = useState(false);

  const setView = useCallback((v: View) => {
    const next = v.z <= MIN_ZOOM ? FIT : v;
    viewRef.current = next;
    setViewState(next);
  }, []);

  useEffect(() => { setView(FIT); }, [src, setView]);

  // (sx, sy) 화면 지점을 고정한 채 배율을 newZ로 바꾼다
  const zoomAt = useCallback((newZ: number, sx?: number, sy?: number) => {
    const box = boxRef.current;
    if (!box) return;
    const r = box.getBoundingClientRect();
    const cx = r.left + r.width / 2;
    const cy = r.top + r.height / 2;
    const px = sx ?? cx;
    const py = sy ?? cy;
    const { z, x, y } = viewRef.current;
    const z2 = clampZoom(newZ, MIN_ZOOM, MAX_ZOOM);
    const ux = (px - cx - x) / z;
    const uy = (py - cy - y) / z;
    setView({ z: z2, x: px - cx - z2 * ux, y: py - cy - z2 * uy });
  }, [setView]);

  // 휠: Ctrl(Cmd)+휠·트랙패드 핀치는 확대/축소, 확대된 상태의 그냥 휠은 이동
  useEffect(() => {
    const box = boxRef.current;
    if (!box) return;
    const handleWheel = (e: WheelEvent) => {
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault();
        zoomAt(viewRef.current.z * (e.deltaY < 0 ? 1.15 : 1 / 1.15), e.clientX, e.clientY);
        return;
      }
      const v = viewRef.current;
      if (v.z <= MIN_ZOOM) return;
      e.preventDefault();
      const dx = e.shiftKey ? e.deltaY : e.deltaX;
      const dy = e.shiftKey ? 0 : e.deltaY;
      setView({ ...v, x: v.x - dx, y: v.y - dy });
    };
    box.addEventListener('wheel', handleWheel, { passive: false });
    return () => box.removeEventListener('wheel', handleWheel);
  }, [zoomAt, setView]);

  // 포인터: 한 손가락/마우스는 끌어서 이동, 두 손가락은 핀치 확대
  const pointers = useRef(new Map<number, { x: number; y: number }>());
  const gesture = useRef<{ kind: 'pan' | 'pinch'; sx: number; sy: number; dist: number; view: View } | null>(null);
  const moved = useRef(false);
  // 포인터 캡처 중에는 click의 target이 틀 자신으로 바뀌므로, 누른 곳을 따로 기억한다
  const downOnBackground = useRef(false);

  const startGesture = () => {
    const pts = [...pointers.current.values()];
    if (pts.length >= 2) {
      const [a, b] = pts;
      gesture.current = { kind: 'pinch', sx: (a.x + b.x) / 2, sy: (a.y + b.y) / 2, dist: Math.hypot(a.x - b.x, a.y - b.y) || 1, view: viewRef.current };
    } else if (pts.length === 1) {
      gesture.current = { kind: 'pan', sx: pts[0].x, sy: pts[0].y, dist: 0, view: viewRef.current };
    } else {
      gesture.current = null;
    }
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (e.pointerType === 'mouse' && e.button !== 0) return;
    if (pointers.current.size === 0) {
      moved.current = false;
      downOnBackground.current = e.target === e.currentTarget;
    }
    e.currentTarget.setPointerCapture(e.pointerId);
    pointers.current.set(e.pointerId, { x: e.clientX, y: e.clientY });
    startGesture();
    setGesturing(true);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    if (!pointers.current.has(e.pointerId)) return;
    pointers.current.set(e.pointerId, { x: e.clientX, y: e.clientY });
    const g = gesture.current;
    const box = boxRef.current;
    if (!g || !box) return;
    const pts = [...pointers.current.values()];
    if (g.kind === 'pinch' && pts.length >= 2) {
      moved.current = true;
      const [a, b] = pts;
      const r = box.getBoundingClientRect();
      const cx = r.left + r.width / 2;
      const cy = r.top + r.height / 2;
      const mx = (a.x + b.x) / 2;
      const my = (a.y + b.y) / 2;
      const z2 = clampZoom(g.view.z * (Math.hypot(a.x - b.x, a.y - b.y) / g.dist), MIN_ZOOM, MAX_ZOOM);
      const ux = (g.sx - cx - g.view.x) / g.view.z;
      const uy = (g.sy - cy - g.view.y) / g.view.z;
      setView({ z: z2, x: mx - cx - z2 * ux, y: my - cy - z2 * uy });
    } else if (g.kind === 'pan' && pts.length === 1) {
      const dx = pts[0].x - g.sx;
      const dy = pts[0].y - g.sy;
      if (Math.abs(dx) > 4 || Math.abs(dy) > 4) moved.current = true;
      if (g.view.z > MIN_ZOOM) setView({ ...g.view, x: g.view.x + dx, y: g.view.y + dy });
    }
  };

  const handlePointerUp = (e: React.PointerEvent<HTMLDivElement>) => {
    pointers.current.delete(e.pointerId);
    startGesture(); // 핀치 중 한 손가락을 떼면 남은 손가락으로 이어서 이동
    if (pointers.current.size === 0) setGesturing(false);
  };

  const handleClick = (e: React.MouseEvent<HTMLDivElement>) => {
    e.stopPropagation();
    if (moved.current) return; // 끌기 끝의 클릭은 무시 (창이 닫히지 않게)
    // 확대 중에는 빈 곳을 눌러도 닫지 않는다 (두 번 클릭·이동 중 실수로 닫히지 않게)
    if (downOnBackground.current && viewRef.current.z <= MIN_ZOOM) onBackgroundClick?.();
  };

  const handleDoubleClick = (e: React.MouseEvent<HTMLDivElement>) => {
    if (viewRef.current.z > MIN_ZOOM + 0.01) setView(FIT);
    else zoomAt(2.5, e.clientX, e.clientY);
  };

  // 원본 크기(100%): 창에 맞춘 크기 대비 실제 픽셀 크기
  const actualSizeZoom = () => {
    const img = imgRef.current;
    if (!img || !img.clientWidth) return 1;
    return Math.max(MIN_ZOOM, img.naturalWidth / img.clientWidth);
  };

  const btn = 'p-1.5 rounded-lg text-slate-300 hover:text-white hover:bg-slate-700 transition-colors disabled:opacity-40';
  const zoomed = view.z > MIN_ZOOM;

  return (
    <div
      ref={boxRef}
      data-testid="lightbox-zoom-area"
      className={`relative w-full flex-1 min-h-0 flex items-center justify-center overflow-hidden select-none touch-none ${zoomed ? (gesturing ? 'cursor-grabbing' : 'cursor-grab') : ''}`}
      onPointerDown={handlePointerDown}
      onPointerMove={handlePointerMove}
      onPointerUp={handlePointerUp}
      onPointerCancel={handlePointerUp}
      onClick={handleClick}
      onDoubleClick={handleDoubleClick}
    >
      <img
        ref={imgRef}
        src={src}
        alt={alt}
        draggable={false}
        className="max-w-full max-h-full object-contain rounded-xl border border-slate-700/60 shadow-2xl"
        style={{
          transform: `translate(${view.x}px, ${view.y}px) scale(${view.z})`,
          transformOrigin: 'center center',
          transition: gesturing ? 'none' : 'transform 0.12s ease-out',
        }}
      />

      {/* 확대 조절 막대 */}
      <div
        className="absolute bottom-3 left-1/2 -translate-x-1/2 flex items-center gap-0.5 px-1.5 py-1 rounded-xl bg-slate-900/90 border border-slate-700/80 shadow-xl backdrop-blur-sm"
        onPointerDown={(e) => e.stopPropagation()}
        onClick={(e) => e.stopPropagation()}
        onDoubleClick={(e) => e.stopPropagation()}
      >
        <button type="button" className={btn} onClick={() => zoomAt(view.z / 1.25)} disabled={!zoomed} title="축소 (Ctrl+휠 아래)">
          <ZoomOut size={15} />
        </button>
        <span className="w-12 text-center text-[11px] font-bold text-slate-200 tabular-nums" data-testid="lightbox-zoom-label">
          {Math.round(view.z * 100)}%
        </span>
        <button type="button" className={btn} onClick={() => zoomAt(view.z * 1.25)} disabled={view.z >= MAX_ZOOM} title="확대 (Ctrl+휠 위, 두 번 클릭)">
          <ZoomIn size={15} />
        </button>
        <span className="w-px h-4 bg-slate-700 mx-1" />
        <button type="button" className={`${btn} text-[11px] font-semibold px-2`} onClick={() => setView(FIT)} title="창에 맞춤">
          <span className="flex items-center gap-1"><Maximize2 size={12} />맞춤</span>
        </button>
        <button type="button" className={`${btn} text-[11px] font-semibold px-2`} onClick={() => zoomAt(actualSizeZoom())} title="원본 픽셀 크기로 보기">
          원본
        </button>
      </div>
    </div>
  );
};
