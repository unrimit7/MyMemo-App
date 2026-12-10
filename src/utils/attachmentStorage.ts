import type { AttachmentItem } from '../types';
import { saveAttachmentBlob } from '../services/db';
import { getAttachmentBlobOrFetch } from '../services/githubAttachments';
import { decodeBytesSmart } from './hexViewer';

export const IDB_BLOB_PREFIX = 'idb-blob:';
// 10MB 초과 파일은 IndexedDB 별도 바이너리(Blob) 스토어에 저장하여 메모 목록 로딩/타이핑 지연 및 메모리 낭비 방지
export const LARGE_ATTACHMENT_THRESHOLD_BYTES = 10 * 1024 * 1024;
export const PREVIEW_HEAD_BYTES = 16384; // 상위 미리보기용 앞부분 16KB

export function isIdbBlobRef(data?: string): boolean {
  return Boolean(data && data.startsWith(IDB_BLOB_PREFIX));
}

export function getIdbBlobKey(data: string): string {
  return data.startsWith(IDB_BLOB_PREFIX) ? data.slice(IDB_BLOB_PREFIX.length) : data;
}

export function formatAttachmentSize(bytes?: number): string {
  if (bytes === undefined || bytes === null || isNaN(bytes)) return '';
  if (bytes >= 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
  if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  if (bytes >= 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${bytes} B`;
}

export function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined' && typeof btoa === 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const sub = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
    parts.push(String.fromCharCode.apply(null, sub as unknown as number[]));
  }
  return btoa(parts.join(''));
}

/**
 * 거대한 Data URL/Base64 문자열에서 앞부분 최대 maxBytes 분량만 잘라 디코딩합니다.
 * 수십~수백 MB 파일 미리보기 시 전체 문자열 atob() 호출로 인한 UI 멈춤을 원천 방지합니다.
 */
export function decodeBase64Prefix(
  dataOrBase64: string,
  maxBytes: number
): { bytes: Uint8Array; isTruncated: boolean } {
  const commaIdx = dataOrBase64.indexOf(',');
  const rawBase64 = commaIdx !== -1 ? dataOrBase64.slice(commaIdx + 1) : dataOrBase64;
  // Base64는 4글자당 3바이트이므로 4의 배수 길이로 안전하게 절단
  const maxChars = Math.ceil(maxBytes / 3) * 4;
  const isTruncated = rawBase64.length > maxChars;
  const sliceStr = isTruncated ? rawBase64.slice(0, maxChars) : rawBase64;

  const binary = atob(sliceStr.replace(/\s+/g, ''));
  const targetLen = Math.min(binary.length, maxBytes);
  const bytes = new Uint8Array(targetLen);
  for (let i = 0; i < targetLen; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return { bytes, isTruncated };
}

/**
 * 잘린 앞부분 바이트 슬라이스에서 마지막 멀티바이트 문자 절단으로 인한 UTF-8 오판을 방지하고 스마트 디코딩합니다.
 */
export function decodeTextPreviewPrefix(
  bytes: Uint8Array,
  isTruncated: boolean
): { text: string; encoding: 'utf-8' | 'euc-kr' } {
  if (!isTruncated || bytes.length === 0) {
    return decodeBytesSmart(bytes);
  }

  // 잘린 경계에서 1~3바이트가 잘려 UTF-8 strict 디코더가 EUC-KR로 오판하지 않도록 끝 0..3바이트 보정 시도
  const maxTrim = Math.min(3, bytes.length - 1);
  for (let trim = 0; trim <= maxTrim; trim++) {
    const candidate = trim === 0 ? bytes : bytes.subarray(0, bytes.length - trim);
    try {
      const text = new TextDecoder('utf-8', { fatal: true }).decode(candidate);
      return { text, encoding: 'utf-8' };
    } catch {
      // 다음 trim 시도
    }
  }

  // UTF-8이 아니면 EUC-KR(CP949)로 디코딩
  return decodeBytesSmart(bytes);
}

// 인메모리 Blob ObjectURL 캐시 (key: blobKey = attId)
const idbBlobUrlCache = new Map<string, string>();
const hydratingKeys = new Set<string>();

export function getCachedIdbBlobUrl(blobKey: string): string | undefined {
  return idbBlobUrlCache.get(blobKey);
}

export function setCachedIdbBlobUrl(blobKey: string, blob: Blob): string {
  const prev = idbBlobUrlCache.get(blobKey);
  if (prev) {
    try {
      URL.revokeObjectURL(prev);
    } catch {
      // ignore
    }
  }
  const url = URL.createObjectURL(blob);
  idbBlobUrlCache.set(blobKey, url);
  return url;
}

export function invalidateIdbBlobUrl(blobKey?: string): void {
  if (blobKey) {
    const prev = idbBlobUrlCache.get(blobKey);
    if (prev) {
      try {
        URL.revokeObjectURL(prev);
      } catch {
        // ignore
      }
      idbBlobUrlCache.delete(blobKey);
    }
  } else {
    idbBlobUrlCache.forEach((url) => {
      try {
        URL.revokeObjectURL(url);
      } catch {
        // ignore
      }
    });
    idbBlobUrlCache.clear();
  }
}

/**
 * 노트의 idb-blob: 첨부파일들을 IndexedDB에서 비동기로 읽어 ObjectURL 캐시에 올립니다.
 * 새로 캐싱된 항목이 하나라도 있으면 true를 반환하여 UI 리렌더링을 트리거할 수 있습니다.
 */
export async function hydrateAttachmentBlobUrls(
  attachments?: Record<string, AttachmentItem>
): Promise<boolean> {
  if (!attachments || typeof indexedDB === 'undefined' || typeof URL === 'undefined') {
    return false;
  }
  let hydratedAny = false;
  for (const att of Object.values(attachments)) {
    if (!att?.data || !isIdbBlobRef(att.data)) continue;
    const key = getIdbBlobKey(att.data);
    if (idbBlobUrlCache.has(key) || hydratingKeys.has(key)) continue;

    hydratingKeys.add(key);
    try {
      const blob = await getAttachmentBlobOrFetch(key, att.type);
      if (blob) {
        setCachedIdbBlobUrl(key, blob);
        hydratedAny = true;
      }
    } catch (err) {
      console.warn(`Blob 하이드레이션 실패 (${key}):`, err);
    } finally {
      hydratingKeys.delete(key);
    }
  }
  return hydratedAny;
}

export async function extractPreviewHeadBase64(
  fileOrBlob: Blob,
  maxBytes: number = PREVIEW_HEAD_BYTES
): Promise<string> {
  const headSlice = fileOrBlob.slice(0, maxBytes);
  const buf = await headSlice.arrayBuffer();
  return bytesToBase64(new Uint8Array(buf));
}

export async function blobToDataUrl(blob: Blob, fallbackMimeType?: string): Promise<string> {
  if (typeof FileReader !== 'undefined') {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result as string);
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  }
  const buf = await blob.arrayBuffer();
  const base64 = bytesToBase64(new Uint8Array(buf));
  const mime = blob.type || fallbackMimeType || 'application/octet-stream';
  return `data:${mime};base64,${base64}`;
}

export function dataUrlToBlob(dataUrl: string, fallbackType: string = 'application/octet-stream'): Blob {
  const commaIdx = dataUrl.indexOf(',');
  if (commaIdx === -1) {
    return new Blob([dataUrl], { type: fallbackType });
  }
  const header = dataUrl.slice(0, commaIdx);
  const base64 = dataUrl.slice(commaIdx + 1).replace(/\s+/g, '');
  const mimeMatch = header.match(/:(.*?);/);
  const mime = mimeMatch ? mimeMatch[1] : fallbackType;
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new Blob([bytes], { type: mime });
}

/**
 * 파일을 AttachmentItem으로 저장합니다.
 * 10MB 초과 시 Base64 문자열 대신 IndexedDB `attachment_blobs` 스토어에 Blob 원형으로 저장합니다.
 */
export async function storeAttachmentFile(
  fileOrBlob: Blob,
  attId: string,
  name: string,
  mimeType: string
): Promise<AttachmentItem> {
  const resolvedMime = mimeType || fileOrBlob.type || 'application/octet-stream';
  const useIdbBlob =
    typeof indexedDB !== 'undefined' && fileOrBlob.size > LARGE_ATTACHMENT_THRESHOLD_BYTES;

  if (useIdbBlob) {
    await saveAttachmentBlob(attId, fileOrBlob, { name, type: resolvedMime });
    const previewHeadBase64 = await extractPreviewHeadBase64(fileOrBlob, PREVIEW_HEAD_BYTES);
    if (typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
      setCachedIdbBlobUrl(attId, fileOrBlob);
    }
    return {
      id: attId,
      name,
      type: resolvedMime,
      data: `${IDB_BLOB_PREFIX}${attId}`,
      size: fileOrBlob.size,
      previewHeadBase64,
    };
  }

  const dataUrl = await blobToDataUrl(fileOrBlob, resolvedMime);
  return {
    id: attId,
    name,
    type: resolvedMime,
    data: dataUrl,
    size: fileOrBlob.size,
  };
}

/**
 * 뷰어/다운로드/HexEditor용 URL 또는 Data URL 반환 (idb-blob은 빠른 blob: URL 반환)
 */
export async function resolveAttachmentUrlOrData(att: AttachmentItem): Promise<string> {
  if (!att?.data) return '';
  if (!isIdbBlobRef(att.data)) return att.data;

  const key = getIdbBlobKey(att.data);
  const cached = getCachedIdbBlobUrl(key);
  if (cached) return cached;

  const blob = await getAttachmentBlobOrFetch(key, att.type);
  if (!blob) {
    throw new Error(`로컬 대용량 첨부 데이터(${att.name})를 IndexedDB에서 찾지 못했습니다.`);
  }
  return setCachedIdbBlobUrl(key, blob);
}

/**
 * 편집 모달(DOCX/Excel/HWP/PDF/PPTX)이나 동기화/백업용 Base64 Data URL 반환
 */
export async function resolveAttachmentDataUrl(att: AttachmentItem): Promise<string> {
  if (!att?.data) return '';
  if (!isIdbBlobRef(att.data)) return att.data;

  const key = getIdbBlobKey(att.data);
  const blob = await getAttachmentBlobOrFetch(key, att.type);
  if (!blob) {
    throw new Error(`로컬 대용량 첨부 데이터(${att.name})를 IndexedDB에서 찾지 못했습니다.`);
  }
  return blobToDataUrl(blob, att.type);
}

/**
 * Data URL, blob: URL, idb-blob: 참조로부터 직접 Uint8Array 바이트 배열 추출
 */
export async function resolveBytesFromDataOrUrl(dataOrUrl: string): Promise<Uint8Array> {
  if (!dataOrUrl) return new Uint8Array(0);
  if (isIdbBlobRef(dataOrUrl)) {
    const blob = await getAttachmentBlobOrFetch(getIdbBlobKey(dataOrUrl));
    if (!blob) throw new Error('IndexedDB Blob 데이터를 찾지 못했습니다.');
    return new Uint8Array(await blob.arrayBuffer());
  }
  if (dataOrUrl.startsWith('blob:') || dataOrUrl.startsWith('http:') || dataOrUrl.startsWith('https:')) {
    const res = await fetch(dataOrUrl);
    return new Uint8Array(await res.arrayBuffer());
  }
  const commaIdx = dataOrUrl.indexOf(',');
  const base64 = (commaIdx !== -1 ? dataOrUrl.slice(commaIdx + 1) : dataOrUrl).replace(/\s+/g, '');
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

/**
 * 편집 모달 등에서 수정된 결과(Blob 또는 Data URL)를 기존 첨부파일 사전에 반영합니다.
 * 10MB 초과 또는 기존 idb-blob 항목은 IndexedDB Blob 스토어에 직접 저장합니다.
 */
export async function saveUpdatedAttachmentRecord(
  existingAtt: AttachmentItem | undefined,
  attId: string,
  updatedData: Blob | string,
  extra?: Partial<AttachmentItem>
): Promise<AttachmentItem> {
  const mime = extra?.type || existingAtt?.type || 'application/octet-stream';
  const name = extra?.name || existingAtt?.name || attId;

  const blob =
    typeof updatedData === 'string'
      ? dataUrlToBlob(updatedData, mime)
      : updatedData;

  const shouldUseBlobStore =
    typeof indexedDB !== 'undefined' &&
    (isIdbBlobRef(existingAtt?.data) || blob.size > LARGE_ATTACHMENT_THRESHOLD_BYTES);

  if (shouldUseBlobStore) {
    await saveAttachmentBlob(attId, blob, { name, type: mime });
    const previewHeadBase64 = await extractPreviewHeadBase64(blob, PREVIEW_HEAD_BYTES);
    if (typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
      setCachedIdbBlobUrl(attId, blob);
    }
    return {
      ...(existingAtt || ({ id: attId, name, type: mime, data: '' } as AttachmentItem)),
      ...extra,
      id: attId,
      name,
      type: mime,
      data: `${IDB_BLOB_PREFIX}${attId}`,
      size: blob.size,
      previewHeadBase64,
      // 대용량 파일은 메모리/DB 폭증 방지를 위해 originalData 중복 보관 생략
      originalData: undefined,
      originalDate: undefined,
    };
  }

  const dataUrl = typeof updatedData === 'string' ? updatedData : await blobToDataUrl(blob, mime);
  return {
    ...(existingAtt || ({ id: attId, name, type: mime, data: '' } as AttachmentItem)),
    ...extra,
    id: attId,
    name,
    type: mime,
    data: dataUrl,
    size: blob.size,
  };
}
