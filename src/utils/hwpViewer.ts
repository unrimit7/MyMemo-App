import init, { HwpDocument } from '@rhwp/core';
import { isIdbBlobRef, resolveBytesFromDataOrUrl } from './attachmentStorage';

// 편집기(rhwp studio)와 동일한 wasm 1개를 공유하여 번들 중복 및 프리캐시 19MB 낭비 방지
const wasmUrl = `${import.meta.env.BASE_URL}rhwp/assets/rhwp_bg-B5Jf95sq.wasm`;

let isInitialized = false;
let initPromise: Promise<any> | null = null;

// rhwp WASM이 텍스트 너비를 계산할 때 사용하는 필수 콜백 등록
let measureCtx: CanvasRenderingContext2D | null = null;
let lastMeasureFont = '';

function ensureMeasureTextRegistered() {
  if (typeof window === 'undefined') return;
  if (!(globalThis as any).measureTextWidth) {
    (globalThis as any).measureTextWidth = (font: string, text: string) => {
      if (!measureCtx) {
        const c = document.createElement('canvas');
        measureCtx = c.getContext('2d');
      }
      if (measureCtx) {
        if (font !== lastMeasureFont) {
          measureCtx.font = font;
          lastMeasureFont = font;
        }
        return measureCtx.measureText(text || '').width;
      }
      return (text || '').length * 8;
    };
  }
}

export async function initHwpWasm(): Promise<void> {
  if (isInitialized) return;
  if (initPromise) return initPromise;

  ensureMeasureTextRegistered();

  initPromise = (async () => {
    try {
      await init({ module_or_path: wasmUrl });
      isInitialized = true;
    } catch (err) {
      console.error('rhwp WASM 초기화 실패:', err);
      initPromise = null;
      throw err;
    }
  })();

  return initPromise;
}

const hwpDocCache = new Map<string, HwpDocument>();

/**
 * 특정 첨부파일 ID 또는 전체 HWP 캐시를 무효화(삭제)합니다.
 */
export function invalidateHwpCache(cacheKey?: string): void {
  if (cacheKey) {
    for (const key of Array.from(hwpDocCache.keys())) {
      if (key === cacheKey || key.startsWith(`${cacheKey}_`) || key.includes(cacheKey)) {
        try {
          hwpDocCache.get(key)?.free?.();
        } catch {
          // ignore
        }
        hwpDocCache.delete(key);
      }
    }
  } else {
    hwpDocCache.forEach((doc) => {
      try {
        doc.free?.();
      } catch {
        // ignore
      }
    });
    hwpDocCache.clear();
  }
}

export async function loadHwpDocument(dataOrUrl: string, cacheKey?: string): Promise<HwpDocument> {
  // 데이터 내용의 길이와 끝 부분 서명을 포함시켜 내용이 수정되면 자동으로 새 캐시 키가 생성되도록 보장
  const dataSignature = `${dataOrUrl.length}_${dataOrUrl.slice(-40)}`;
  // 절대 단순 slice(0, 80)을 키로 쓰지 않음 (모든 HWP 파일의 OLE 헤더가 동일하기 때문)
  const key = cacheKey ? `${cacheKey}_${dataSignature}` : `hwp_${dataSignature}`;

  if (hwpDocCache.has(key)) {
    return hwpDocCache.get(key)!;
  }

  await initHwpWasm();

  let bytes: Uint8Array;
  if (isIdbBlobRef(dataOrUrl)) {
    bytes = await resolveBytesFromDataOrUrl(dataOrUrl);
  } else if (dataOrUrl.startsWith('data:')) {
    const commaIdx = dataOrUrl.indexOf(',');
    const base64 = commaIdx !== -1 ? dataOrUrl.slice(commaIdx + 1) : dataOrUrl;
    const binary = atob(base64);
    bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
  } else if (dataOrUrl.startsWith('blob:') || dataOrUrl.startsWith('http')) {
    const resp = await fetch(dataOrUrl);
    const buf = await resp.arrayBuffer();
    bytes = new Uint8Array(buf);
  } else {
    const binary = atob(dataOrUrl);
    bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
  }

  const doc = new HwpDocument(bytes);
  hwpDocCache.set(key, doc);
  return doc;
}

/**
 * HWP 문서의 특정 페이지를 SVG 문자열로 렌더링합니다.
 */
export function renderHwpPageToSvg(doc: HwpDocument, pageIndex: number): string {
  try {
    return doc.renderPageSvg(pageIndex);
  } catch (err) {
    console.error('HWP 페이지 SVG 렌더링 실패:', err);
    throw err;
  }
}

/**
 * HWP 문서의 본문 텍스트를 추출하여 마크다운 메모에 바로 삽입할 수 있는 텍스트로 변환합니다.
 */
export function extractHwpText(doc: HwpDocument): string {
  try {
    let rawText = '';
    if (typeof doc.getTextFileUnicode === 'function') {
      rawText = doc.getTextFileUnicode();
    } else if (typeof doc.getTextFileText === 'function') {
      rawText = doc.getTextFileText();
    }
    return rawText.trim();
  } catch (err) {
    console.error('HWP 텍스트 추출 실패:', err);
    return '';
  }
}

/**
 * SVG 문자열을 90도 단위(0, 90, 180, 270도)로 시계방향 회전하여
 * viewBox 및 내부 좌표계를 완벽히 변환합니다.
 */
export function rotateSvg(svgStr: string, degrees: number): string {
  const normalizedDeg = ((degrees % 360) + 360) % 360;
  if (normalizedDeg === 0) return svgStr;

  const vbMatch = svgStr.match(/viewBox=["']\s*([-\d.]+)\s+([-\d.]+)\s+([\d.]+)\s+([\d.]+)\s*["']/i);
  if (!vbMatch) return svgStr;

  const w = parseFloat(vbMatch[3]);
  const h = parseFloat(vbMatch[4]);

  const openTagEnd = svgStr.indexOf('>');
  if (openTagEnd === -1) return svgStr;

  const closeTagStart = svgStr.lastIndexOf('</svg>');
  if (closeTagStart === -1) return svgStr;

  let openTag = svgStr.slice(0, openTagEnd + 1);
  const innerContent = svgStr.slice(openTagEnd + 1, closeTagStart);

  let newVb = '';
  let transform = '';

  if (normalizedDeg === 90) {
    newVb = `0 0 ${h} ${w}`;
    transform = `rotate(90) translate(0, -${h})`;
  } else if (normalizedDeg === 180) {
    newVb = `0 0 ${w} ${h}`;
    transform = `rotate(180) translate(-${w}, -${h})`;
  } else if (normalizedDeg === 270) {
    newVb = `0 0 ${h} ${w}`;
    transform = `rotate(270) translate(-${w}, 0)`;
  }

  openTag = openTag.replace(/viewBox=["'][^"']*["']/i, `viewBox="${newVb}"`);
  openTag = openTag.replace(/\s+(?:width|height)=["'][^"']*["']/gi, '');

  return `${openTag}<g transform="${transform}">${innerContent}</g></svg>`;
}

