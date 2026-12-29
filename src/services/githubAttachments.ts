import type { AttachmentItem, GitHubConfig } from '../types';
import { getAttachmentBlob, getGitHubConfig, saveAttachmentBlob } from './db';

/**
 * GitHub 동기화 v2: 첨부파일을 메모(.md)에서 분리하여 내용 해시(SHA-256) 이름의 별도 파일로 저장합니다.
 *
 * - 저장소 경로: attachments/<해시 앞 2글자>/<해시>.<확장자>  (원본 바이트 그대로 저장)
 * - 메모 .md에는 { data: '', blobRef: <해시>, blobPath: <경로> } 참조만 남깁니다.
 * - 같은 내용의 파일은 같은 경로가 되므로 한 번만 업로드됩니다.
 * - 기기 로컬에서는 'idb-blob:sha256:<해시>.<확장자>' 키로 보관하며, 없으면 열 때 GitHub에서 받아옵니다.
 *   (이 키의 내용은 해시로 고정되어 절대 덮어쓰지 않습니다. 편집 결과는 항상 첨부 id 키에 저장됩니다.)
 */

export const ATTACHMENTS_DIR = 'attachments';
export const SHA256_KEY_PREFIX = 'sha256:';
// GitHub 단일 파일 한도(100MB)와 전송 시 Base64 팽창을 고려하여, 이 크기 이상 첨부는 원본 기기에만 보관
export const DEVICE_ONLY_ATTACHMENT_BYTES = 90 * 1024 * 1024;
// 이 크기 이하 첨부는 다운로드 시 바로 받아 기존처럼 메모 안(Data URL)에 보관, 초과 시 열 때 받기
export const EAGER_DOWNLOAD_MAX_BYTES = 10 * 1024 * 1024;

export async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const digest = await crypto.subtle.digest('SHA-256', bytes as unknown as BufferSource);
  return Array.from(new Uint8Array(digest))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
}

export function attachmentExt(name?: string): string {
  const m = (name || '').match(/\.([A-Za-z0-9]{1,8})$/);
  return m ? `.${m[1].toLowerCase()}` : '';
}

export function attachmentBlobPath(hash: string, ext: string): string {
  return `${ATTACHMENTS_DIR}/${hash.slice(0, 2)}/${hash}${ext}`;
}

export function sha256BlobKey(hash: string, ext: string): string {
  return `${SHA256_KEY_PREFIX}${hash}${ext}`;
}

export function parseSha256BlobKey(key: string): { hash: string; ext: string; path: string } | null {
  const m = key.match(/^sha256:([0-9a-f]{64})(\.[a-z0-9]{1,8})?$/);
  if (!m) return null;
  const ext = m[2] || '';
  return { hash: m[1], ext, path: attachmentBlobPath(m[1], ext) };
}

export function isSha256BlobKey(key?: string): boolean {
  return Boolean(key && parseSha256BlobKey(key));
}

/** 원격 첨부(raw) 다운로드. GitHub Contents API raw 모드는 100MB까지 지원합니다. */
export async function fetchRemoteAttachmentBlob(
  config: GitHubConfig,
  path: string,
  mimeType?: string
): Promise<Blob> {
  const encodedPath = path.split('/').map((seg) => encodeURIComponent(seg)).join('/');
  const branch = encodeURIComponent(config.branch || 'main');
  const url = `https://api.github.com/repos/${config.owner}/${config.repo}/contents/${encodedPath}?ref=${branch}`;
  const res = await fetch(url, {
    headers: {
      Authorization: `token ${config.token}`,
      Accept: 'application/vnd.github.raw',
    },
  });
  if (!res.ok) {
    throw new Error(`첨부파일 다운로드 실패 (${res.status}): ${path}`);
  }
  const buf = await res.arrayBuffer();
  return new Blob([buf], { type: mimeType || 'application/octet-stream' });
}

const inflightRemoteFetches = new Map<string, Promise<Blob | undefined>>();

/**
 * 로컬 Blob 저장소에서 키로 찾고, 해시 키인데 로컬에 없으면 GitHub에서 받아 저장한 뒤 반환합니다.
 */
export async function getAttachmentBlobOrFetch(key: string, mimeType?: string): Promise<Blob | undefined> {
  const local = await getAttachmentBlob(key);
  if (local) return local;

  const parsed = parseSha256BlobKey(key);
  if (!parsed) return undefined;

  const existing = inflightRemoteFetches.get(key);
  if (existing) return existing;

  const task = (async () => {
    const config = await getGitHubConfig();
    if (!config || !config.isConnected || !config.token) {
      throw new Error('아직 이 기기로 받지 않은 첨부파일입니다. GitHub 연결 후 다시 열어 주세요.');
    }
    let blob: Blob;
    try {
      blob = await fetchRemoteAttachmentBlob(config, parsed.path, mimeType);
    } catch (err: any) {
      if (String(err?.message || '').includes('(404)')) {
        throw new Error('이 첨부파일은 다른 기기에서 새 버전으로 바뀌었습니다. [동기화]를 누른 뒤 다시 열어 주세요.');
      }
      throw new Error(`아직 이 기기로 받지 않은 첨부파일입니다. 인터넷 연결을 확인한 뒤 다시 열어 주세요. (${err?.message || err})`);
    }
    await saveAttachmentBlob(key, blob, { type: blob.type });
    return blob;
  })();

  inflightRemoteFetches.set(key, task);
  try {
    return await task;
  } finally {
    inflightRemoteFetches.delete(key);
  }
}

/**
 * 원격 메모 첨부 메타에서 로컬에 남기지 않을 필드를 정리합니다.
 * blobRef(해시)는 편집 후 낡은 값이 될 수 있어 로컬에 두지 않고, 업로드 때마다 내용으로 다시 계산합니다.
 * blobPath는 '원격 .md가 참조하는 첨부 경로' 기록으로 남겨 미사용 첨부 정리 판단에 사용합니다.
 */
function stripRemoteFields(att: AttachmentItem): AttachmentItem {
  const { blobRef: _blobRef, ...rest } = att;
  return rest as AttachmentItem;
}

function bytesToDataUrl(bytes: Uint8Array, mime: string): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, Math.min(i + chunk, bytes.length)) as unknown as number[]);
  }
  return `data:${mime || 'application/octet-stream'};base64,${btoa(binary)}`;
}

function dataUrlBytes(dataUrl: string): Uint8Array | null {
  if (!dataUrl.startsWith('data:')) return null;
  const comma = dataUrl.indexOf(',');
  if (comma === -1) return null;
  try {
    const bin = atob(dataUrl.slice(comma + 1).replace(/\s+/g, ''));
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  } catch {
    return null;
  }
}

/**
 * GitHub에서 받은 메모의 첨부 목록을 이 기기에서 쓸 수 있는 형태로 바꿉니다.
 * - 구버전(첨부 내장) 항목은 그대로 둡니다.
 * - 해시 참조 항목: 10MB 이하는 바로 받아 Data URL로, 큰 파일은 'idb-blob:sha256:…'로 두고 열 때 받습니다.
 *   같은 id의 로컬 첨부가 이미 같은 내용이면 다시 받지 않습니다.
 * - 기기 전용(deviceOnly) 항목: 이 기기에 같은 id의 원본이 있으면 그 원본을 유지합니다.
 */
export async function materializeRemoteAttachments(
  config: GitHubConfig,
  remoteAtts: Record<string, AttachmentItem> | undefined,
  localAtts: Record<string, AttachmentItem> | undefined
): Promise<Record<string, AttachmentItem> | undefined> {
  if (!remoteAtts) return remoteAtts;
  const result: Record<string, AttachmentItem> = await materializeInner(config, remoteAtts, localAtts);

  // 되돌리기용 원본(originalData)은 기본적으로 편집한 기기에만 있으므로,
  // 다른 기기에서 고친 버전을 받아 와도 이 기기의 원본 보관본은 그대로 유지
  for (const [id, att] of Object.entries(result)) {
    const local = localAtts?.[id];
    if (!att || !local?.originalData || att.originalData) continue;
    result[id] = { ...att, originalData: local.originalData, originalDate: local.originalDate };
  }
  return result;
}

async function materializeInner(
  config: GitHubConfig,
  remoteAtts: Record<string, AttachmentItem>,
  localAtts: Record<string, AttachmentItem> | undefined
): Promise<Record<string, AttachmentItem>> {
  const result: Record<string, AttachmentItem> = {};

  for (const [id, att] of Object.entries(remoteAtts)) {
    const local = localAtts?.[id];

    if (att.deviceOnly && !att.blobRef) {
      if (local?.data) {
        result[id] = { ...stripRemoteFields(att), data: local.data, previewHeadBase64: local.previewHeadBase64, deviceOnly: undefined };
      } else {
        result[id] = { ...stripRemoteFields(att), data: '' };
      }
      continue;
    }

    if (!att.blobRef || !/^[0-9a-f]{64}$/.test(att.blobRef)) {
      result[id] = att;
      continue;
    }

    const hash = att.blobRef;
    // 업로드한 기기가 기록한 경로의 확장자를 우선 사용 (이름 변경으로 확장자가 달라져도 정확한 파일을 찾기 위함)
    const pathMatch = (att.blobPath || '').match(/^attachments\/[0-9a-f]{2}\/([0-9a-f]{64})(\.[a-z0-9]{1,8})?$/);
    const ext = pathMatch && pathMatch[1] === hash ? pathMatch[2] || '' : attachmentExt(att.name);
    const key = sha256BlobKey(hash, ext);
    const base = { ...stripRemoteFields(att), blobPath: attachmentBlobPath(hash, ext) };
    const keepPreview = local?.previewHeadBase64;

    // 1) 로컬 첨부가 이미 같은 해시 키를 쓰고 있으면 그대로
    if (local?.data === `idb-blob:${key}`) {
      result[id] = { ...base, data: local.data, previewHeadBase64: keepPreview };
      continue;
    }

    const size = att.size || 0;
    if (size > 0 && size <= EAGER_DOWNLOAD_MAX_BYTES) {
      // 2) 로컬 Data URL 내용이 같으면 재사용
      if (local?.data?.startsWith('data:')) {
        const localBytes = dataUrlBytes(local.data);
        if (localBytes && (await sha256Hex(localBytes)) === hash) {
          result[id] = { ...base, data: local.data };
          continue;
        }
      }
      // 3) 로컬 해시 저장소 또는 원격에서 받아 Data URL로 보관
      try {
        let blob = await getAttachmentBlob(key);
        if (!blob) {
          blob = await fetchRemoteAttachmentBlob(config, attachmentBlobPath(hash, ext), att.type);
        }
        const bytes = new Uint8Array(await blob.arrayBuffer());
        result[id] = { ...base, data: bytesToDataUrl(bytes, att.type) };
        continue;
      } catch (err) {
        console.warn('[GitHub Sync] 소형 첨부 즉시 다운로드 실패, 열 때 다시 시도합니다:', err);
      }
    }

    // 4) 대용량(또는 즉시 다운로드 실패): 열 때 받기
    result[id] = { ...base, data: `idb-blob:${key}`, previewHeadBase64: keepPreview };
  }

  return result;
}
