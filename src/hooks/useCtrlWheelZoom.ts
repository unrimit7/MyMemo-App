// 뷰어 안에서 Ctrl(Cmd)+휠·트랙패드 핀치로 브라우저 대신 내용 배율만 바꾸는 훅
import { useEffect } from 'react';

export function clampZoom(value: number, min: number, max: number) {
  return Math.min(max, Math.max(min, Math.round(value * 100) / 100));
}

export function useCtrlWheelZoom(
  ref: React.RefObject<HTMLElement | null>,
  setZoom: React.Dispatch<React.SetStateAction<number>>,
  { min, max, enabled = true }: { min: number; max: number; enabled?: boolean },
) {
  useEffect(() => {
    const el = ref.current;
    if (!el || !enabled) return;
    const handleWheel = (e: WheelEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      e.preventDefault(); // 브라우저 전체 확대를 막고 내용만 확대
      const factor = e.deltaY < 0 ? 1.1 : 1 / 1.1;
      setZoom((prev) => clampZoom(prev * factor, min, max));
    };
    el.addEventListener('wheel', handleWheel, { passive: false });
    return () => el.removeEventListener('wheel', handleWheel);
  }, [ref, setZoom, min, max, enabled]);
}
