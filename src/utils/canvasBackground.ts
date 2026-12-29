// 일부 휴대폰 브라우저(삼성 인터넷 등)의 '어둡게 보기'는 CSS 바탕색만 어둡게 바꾸고 캔버스에 그린 검은 글자는 그대로 둔다.
// Univer는 시트·수식줄·칸 입력기의 바탕을 CSS로만 칠하므로 검은 바탕에 검은 글자가 된다.
// 캔버스에 그린 색은 바뀌지 않으므로, 각 캔버스 뒤에 바탕색을 칠한 1px 캔버스를 늘여 깐다.
const MARK = 'canvasBackground';

export function keepCanvasBackground(host: HTMLElement): () => void {
  const backings = new Map<HTMLCanvasElement, HTMLCanvasElement>();

  // 칸 입력기 틀에는 그 칸의 채우기 색이 style로 들어 있다. (계산된 색은 브라우저가 바꿨을 수 있어 원래 값을 읽는다)
  const colorOf = (canvas: HTMLElement) => {
    for (let el = canvas.parentElement; el && el !== host; el = el.parentElement) {
      if (el.style.backgroundColor) return el.style.backgroundColor;
    }
    return '#ffffff';
  };

  const sync = () => {
    backings.forEach((back, canvas) => {
      if (!canvas.isConnected) { back.remove(); backings.delete(canvas); }
    });
    host.querySelectorAll<HTMLCanvasElement>('canvas[id^="univer-"]').forEach((canvas) => {
      const parent = canvas.parentElement;
      if (!parent) return;
      let back = backings.get(canvas);
      if (!back || back.parentElement !== parent) {
        back?.remove();
        back = host.ownerDocument.createElement('canvas');
        back.width = 1;
        back.height = 1;
        back.dataset[MARK] = '';
        back.setAttribute('aria-hidden', 'true');
        back.style.cssText = 'position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none';
        parent.insertBefore(back, parent.firstChild);
        backings.set(canvas, back);
      }
      const color = colorOf(canvas);
      if (back.dataset.color === color) return;
      back.dataset.color = color;
      const ctx = back.getContext('2d');
      if (!ctx) return;
      ctx.clearRect(0, 0, 1, 1);
      ctx.fillStyle = color;
      ctx.fillRect(0, 0, 1, 1);
    });
  };

  let frame = 0;
  const observer = new MutationObserver(() => {
    if (!frame) frame = requestAnimationFrame(() => { frame = 0; sync(); });
  });
  observer.observe(host, { childList: true, subtree: true, attributes: true, attributeFilter: ['style'] });
  sync();
  return () => {
    observer.disconnect();
    cancelAnimationFrame(frame);
    backings.forEach((back) => back.remove());
    backings.clear();
  };
}
