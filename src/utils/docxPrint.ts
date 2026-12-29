// 워드 첨부를 인쇄할 쪽으로 나눈다. 편집기와 같은 엔진(SuperDoc)이 계산한 쪽을 그대로 옮겨, 화면에서 본 쪽과 인쇄가 같게 한다.
import { resolveBytesFromDataOrUrl } from './attachmentStorage';

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const LIMIT_MS = 60000;

export interface DocxPrintLayout {
  pages: { widthPx: number; heightPx: number; html: string }[];
  /** 쪽 모양에 필요한 스타일 규칙 */
  css: string;
  /** 엔진이 스크립트로 올린 대체 글꼴. 인쇄용 문서에도 넣어야 같은 모양이 된다 */
  fonts: FontFace[];
}

const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

/** 화면에 걸린 스타일 중 워드 엔진 것만 모은다 (실행 중에 넣은 규칙은 cssRules에만 있다) */
function engineCss(): string {
  const out: string[] = [];
  for (const sheet of Array.from(document.styleSheets)) {
    try {
      for (const rule of Array.from(sheet.cssRules)) {
        // 엔진의 인쇄 전용 규칙은 뺀다 (링크 뒤에 주소를 덧붙여 원본에 없는 글자가 찍힌다)
        if (rule instanceof CSSMediaRule && /print/.test(rule.conditionText)) continue;
        if (/superdoc|\.ts-|\.tsr-|\bsd-/.test(rule.cssText)) out.push(rule.cssText);
      }
    } catch { /* 다른 사이트의 스타일은 읽을 수 없고 필요하지도 않다 */ }
  }
  return out.join('\n');
}

/** 엔진이 닫히면 그림 주소(blob:)가 사라지므로 그림을 문서 안에 넣는다 */
async function keepImages(root: HTMLElement) {
  const done = new Map<string, Promise<string>>();
  const inline = (url: string) => {
    if (!done.has(url)) {
      done.set(url, fetch(url).then((r) => r.blob()).then((blob) => new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result as string);
        reader.onerror = () => reject(reader.error);
        reader.readAsDataURL(blob);
      })));
    }
    return done.get(url)!;
  };
  await Promise.all(Array.from(root.querySelectorAll('img, image')).map(async (el) => {
    const name = el.tagName.toLowerCase() === 'img' ? 'src' : 'href';
    const url = el.getAttribute(name) || el.getAttribute('xlink:href') || '';
    if (url.startsWith('blob:')) el.setAttribute(name, await inline(url));
  }));
  await Promise.all(Array.from(root.querySelectorAll<HTMLElement>('[style*="blob:"]')).map(async (el) => {
    const style = el.getAttribute('style')!;
    const url = style.match(/blob:[^"')&]+/)![0];
    el.setAttribute('style', style.split(url).join(await inline(url)));
  }));
}

/** 모든 쪽이 채워지고 더 바뀌지 않을 때까지 기다린다 */
async function settledPages(root: HTMLElement, failed: () => unknown): Promise<HTMLElement[]> {
  const end = Date.now() + LIMIT_MS;
  let last = '';
  let same = 0;
  while (Date.now() < end) {
    await wait(150);
    if (failed()) throw new Error('워드 문서를 열지 못했습니다. 파일이 손상되었거나 .docx 형식이 아닐 수 있습니다.');
    const pages = Array.from(root.querySelectorAll<HTMLElement>('.superdoc-page'));
    const filled = pages.length > 0 && pages.every((p) => p.dataset.v2PageContent !== 'empty' && p.childElementCount > 0);
    const now = pages.map((p) => `${p.offsetWidth}x${p.offsetHeight}:${p.innerHTML.length}`).join();
    same = filled && now === last ? same + 1 : 0;
    last = now;
    if (same >= 4) return pages;
  }
  throw new Error('워드 문서를 쪽으로 나누는 데 너무 오래 걸립니다.');
}

export async function layoutDocxForPrint(source: string | Blob): Promise<DocxPrintLayout> {
  const [{ SuperDoc }, , blob] = await Promise.all([
    import('superdoc'),
    import('superdoc/style.css'),
    typeof source === 'string' ? resolveBytesFromDataOrUrl(source).then((b) => new Blob([b as any], { type: DOCX })) : source,
  ]);
  const holder = document.createElement('div');
  holder.setAttribute('aria-hidden', 'true');
  holder.inert = true;
  // 눈에는 안 보이지만 배치는 되어야 엔진이 쪽을 채운다
  holder.style.cssText = 'position:fixed;left:-20000px;top:0;width:1700px;height:1200px;overflow:auto;background:#fff;pointer-events:none';
  const mount = holder.appendChild(document.createElement('div'));
  document.body.appendChild(holder);
  let failure: unknown;
  let ready = false;
  let superdoc: InstanceType<typeof SuperDoc> | undefined;
  try {
    superdoc = new SuperDoc({
      selector: mount,
      document: blob,
      documentMode: 'viewing',
      viewing: { trackedChanges: 'markup' },
      layoutEngineOptions: { virtualization: { enabled: false } },
      telemetry: { enabled: false },
    } as any);
    const fail = (e: unknown) => { failure = e || true; };
    superdoc.on('exception', fail);
    superdoc.on('content-error', fail);
    superdoc.on('ready', () => { ready = true; });
    const end = Date.now() + LIMIT_MS;
    while (!ready && !failure && Date.now() < end) await wait(100);
    const live = await settledPages(holder, () => failure);
    // 엔진이 다시 그려도 바뀌지 않게 복사본에서 고친다
    const copy = document.createElement('div');
    copy.append(...live.map((p) => p.cloneNode(true)));
    await keepImages(copy);
    return {
      pages: live.map((p, i) => ({ widthPx: p.offsetWidth, heightPx: p.offsetHeight, html: `<div class="superdoc-layout ts-layout">${copy.children[i].outerHTML}</div>` })),
      css: engineCss(),
      fonts: Array.from(document.fonts).filter((f) => f.status === 'loaded'),
    };
  } finally {
    try { superdoc?.destroy(); } catch { /* 이미 닫힘 */ }
    holder.remove();
  }
}
