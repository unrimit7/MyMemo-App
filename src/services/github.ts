import type { AttachmentItem, GitHubConfig, Note, Project, SyncSummary } from '../types';
import { cleanLegacyAttachments } from '../utils/attachment';
import {
  bytesToBase64,
  getIdbBlobKey,
  isIdbBlobRef,
  resolveBytesFromDataOrUrl,
} from '../utils/attachmentStorage';
import { GitBatch, NonFastForwardError, getRemoteHead, replaceHistoryWithSnapshot } from './gitBatch';
import {
  ATTACHMENTS_DIR,
  DEVICE_ONLY_ATTACHMENT_BYTES,
  attachmentBlobPath,
  attachmentExt,
  materializeRemoteAttachments,
  parseSha256BlobKey,
  sha256Hex,
} from './githubAttachments';
import { 
  saveNote, 
  deleteNote,
  getAllNotes, 
  getNoteById,
  getAttachmentBlob,
  getAllProjects, 
  saveProject, 
  deleteProject,
  getDeletedTombstones, 
  clearDeletedTombstones,
  getDeletedProjects 
} from './db';

// UTF-8 안전한 Base64 인코딩/디코딩
export function utf8ToBase64(str: string): string {
  return btoa(
    encodeURIComponent(str).replace(/%([0-9A-F]{2})/g, (_, p1) =>
      String.fromCharCode(parseInt(p1, 16))
    )
  );
}

export function base64ToUtf8(str: string): string {
  try {
    return decodeURIComponent(
      atob(str.replace(/\s/g, ''))
        .split('')
        .map((c) => '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2))
        .join('')
    );
  } catch {
    return atob(str.replace(/\s/g, ''));
  }
}

function getHeaders(token: string) {
  return {
    Authorization: `token ${token}`,
    Accept: 'application/vnd.github.v3+json',
    'Content-Type': 'application/json',
  };
}

// GitHub Contents API URL 안전한 인코딩 생성
export function getContentsUrl(config: GitHubConfig, path: string): string {
  const encodedPath = path
    .split('/')
    .map((seg) => encodeURIComponent(seg))
    .join('/');
  return `https://api.github.com/repos/${config.owner}/${config.repo}/contents/${encodedPath}`;
}

// 1. 연결 테스트
export async function testGitHubConnection(config: GitHubConfig): Promise<{ success: boolean; message: string }> {
  try {
    const res = await fetch(`https://api.github.com/repos/${config.owner}/${config.repo}`, {
      headers: getHeaders(config.token),
    });

    if (res.status === 200) {
      const data = await res.json();
      return { success: true, message: `성공! 저장소 '${data.full_name}'에 정상 연결되었습니다.` };
    } else if (res.status === 401) {
      return { success: false, message: '인증 실패: 토큰(PAT)이 잘못되었거나 만료되었습니다.' };
    } else if (res.status === 404) {
      return { success: false, message: '저장소를 찾을 수 없습니다. 아이디 또는 레포지토리 이름을 확인해 주세요.' };
    } else {
      const err = await res.json();
      return { success: false, message: `연결 오류 (${res.status}): ${err.message || '알 수 없는 오류'}` };
    }
  } catch (error: any) {
    return { success: false, message: `네트워크 오류: ${error.message}` };
  }
}

// 저장소 용량 조회 (GitHub 집계값, KB 단위. GitHub가 늦게 갱신할 수 있음)
export async function getGitHubRepoSizeKb(config: GitHubConfig): Promise<number> {
  const res = await fetch(`https://api.github.com/repos/${config.owner}/${config.repo}`, {
    headers: getHeaders(config.token),
  });
  if (!res.ok) {
    throw new Error(`저장소 정보 조회 실패 (${res.status})`);
  }
  const data = await res.json();
  return typeof data.size === 'number' ? data.size : 0;
}

/**
 * 저장소 기록 비우기 (되돌릴 수 없음)
 * 1) 먼저 일반 동기화를 실행해 이 기기의 변경을 모두 올리고 안 쓰는 첨부를 정리
 * 2) 현재 파일들만 담은 부모 없는 커밋으로 브랜치를 강제 교체 → 예전 버전 기록 제거
 * 다른 기기는 메모 파일 내용이 같으므로 다시 받거나 충돌 처리 없이 그대로 계속 동기화됩니다.
 */
export async function resetGitHubHistory(config: GitHubConfig): Promise<{ summary: SyncSummary; commitSha: string }> {
  for (let attempt = 0; attempt < 2; attempt++) {
    const summary = await syncWithGitHub(config);
    if (summary.blocked && summary.blocked.length > 0) {
      throw new Error(`동기화되지 않은 메모가 있어 기록 비우기를 중단했습니다: ${summary.blocked[0]}`);
    }
    const head = await getRemoteHead(config);
    if (!head) throw new Error('원격 저장소 브랜치를 찾지 못했습니다.');
    try {
      const commitSha = await replaceHistoryWithSnapshot(
        config,
        head,
        `MyMemo: 저장소 기록 정리 (${new Date().toISOString().slice(0, 10)} 기준 현재 메모와 첨부만 보관)`
      );
      return { summary, commitSha };
    } catch (err) {
      if (err instanceof NonFastForwardError && attempt === 0) continue;
      throw err;
    }
  }
  throw new Error('다른 기기의 동기화와 겹쳐 기록 비우기를 완료하지 못했습니다. 잠시 후 다시 시도해 주세요.');
}

// 폴더 ID로부터 전체 계층 경로 구하기
export function getProjectFolderPath(projectId: string, projects: Project[]): string {
  const parts: string[] = [];
  let curr = projects.find((p) => p.id === projectId);

  while (curr) {
    parts.unshift(curr.name.replace(/[\/\\:*?"<>|]/g, '_'));
    if (!curr.parentId) break;
    curr = projects.find((p) => p.id === curr?.parentId);
  }

  return parts.length > 0 ? parts.join('/') : '기타';
}

// 마크다운 Frontmatter 파서/시리얼라이저
export function serializeNoteToMarkdown(
  note: Note, 
  folderPath: string, 
  syncOriginalBackup: boolean = false
): string {
  // v2: 첨부가 별도 파일(blobRef)로 분리된 메모는 format 2로 표시
  const hasSeparatedAttachments = Object.values(note.attachments || {}).some(
    (a) => Boolean(a?.blobRef) || Boolean(a?.deviceOnly)
  );
  const frontmatter = `---
id: "${note.id}"
title: "${note.title.replace(/"/g, '\\"')}"
folder: "${folderPath.replace(/"/g, '\\"')}"
createdAt: "${note.createdAt}"
updatedAt: "${note.updatedAt}"${hasSeparatedAttachments ? '\nformat: "2"' : ''}
---

`;
  let body = note.content;
  if (note.attachments && Object.keys(note.attachments).length > 0) {
    const attsToSerialize: Record<string, AttachmentItem> = {};
    Object.entries(note.attachments).forEach(([id, att]) => {
      // previewHeadBase64는 로컬 전용 빠른 미리보기 캐시이므로 GitHub 파일에서 제외
      const { previewHeadBase64, originalData, originalDate, ...rest } = att;
      attsToSerialize[id] = syncOriginalBackup
        ? ({ ...rest, ...(originalData ? { originalData } : {}), ...(originalDate ? { originalDate } : {}) } as AttachmentItem)
        : (rest as AttachmentItem);
    });
    const serializedAtts = JSON.stringify(attsToSerialize);
    body += `\n\n<!-- MYMEMO_ATTACHMENTS:\n${serializedAtts}\n:MYMEMO_ATTACHMENTS -->\n`;
  }
  return frontmatter + body;
}

export function parseMarkdownToNote(raw: string): {
  id?: string;
  title?: string;
  folder?: string;
  content: string;
  attachments?: Record<string, AttachmentItem>;
  createdAt?: string;
  updatedAt?: string;
  format?: string;
} {
  const fmRegex = /^---\r?\n([\s\S]*?)\r?\n---\r?\n([\s\S]*)$/;
  const match = raw.match(fmRegex);

  let rawContent = raw;
  const result: any = {};

  if (match) {
    const fmText = match[1];
    rawContent = match[2];

    fmText.split('\n').forEach((line) => {
      const colonIdx = line.indexOf(':');
      if (colonIdx !== -1) {
        const key = line.slice(0, colonIdx).trim();
        let val = line.slice(colonIdx + 1).trim();
        if (val.startsWith('"') && val.endsWith('"')) {
          val = val.slice(1, -1);
        }
        result[key] = val;
      }
    });
  }

  // 첨부파일 딕셔너리 파싱
  let parsedAttachments: Record<string, AttachmentItem> = {};
  const attMatch = rawContent.match(/<!--\s*MYMEMO_ATTACHMENTS:\r?\n([\s\S]*?)\r?\n:MYMEMO_ATTACHMENTS\s*-->/);
  if (attMatch) {
    try {
      parsedAttachments = JSON.parse(attMatch[1]);
      rawContent = rawContent.replace(attMatch[0], '').trim();
    } catch (e) {
      console.warn('첨부파일 파싱 실패:', e);
    }
  }

  // 본문 내 레거시 Base64 자동 정리
  const { content: cleanedContent, attachments: finalAttachments } = cleanLegacyAttachments(
    rawContent,
    parsedAttachments
  );

  result.content = cleanedContent;
  result.attachments = finalAttachments;
  return result;
}

// 2. 단일 파일 업로드/업데이트
export async function uploadFileToGitHub(
  config: GitHubConfig,
  path: string,
  content: string,
  commitMessage: string,
  sha?: string
): Promise<{ success: boolean; sha?: string; error?: string; warning?: string }> {
  try {
    const sizeBytes = new Blob([content]).size;
    const sizeMb = sizeBytes / (1024 * 1024);

    // 100MB 초과: GitHub 단일 파일 업로드 하드 리밋에 걸리므로 동기화 차단 및 원인 표시
    if (sizeMb >= 100) {
      const errorMsg = `메모 크기가 ${sizeMb.toFixed(1)}MB로 GitHub 단일 파일 한도(100MB)를 초과하여 동기화가 차단되었습니다. 첨부파일 크기를 줄여주세요. (경로: ${path})`;
      console.error(`[GitHub Sync] ${errorMsg}`);
      return {
        success: false,
        error: errorMsg,
      };
    }

    let warning: string | undefined;
    // 50MB 초과: 대용량 경고 (사용자 화면 토스트 및 결과에 표시)
    if (sizeMb >= 50) {
      warning = `메모 크기(${sizeMb.toFixed(1)}MB)가 50MB를 초과했습니다. 100MB 초과 시 GitHub 동기화가 차단됩니다. (경로: ${path})`;
      console.warn(`[GitHub Sync] ${warning}`);
    }

    const url = getContentsUrl(config, path);
    const body: any = {
      message: commitMessage,
      content: utf8ToBase64(content),
      branch: config.branch || 'main',
    };
    if (sha) {
      body.sha = sha;
    }

    const res = await fetch(url, {
      method: 'PUT',
      headers: getHeaders(config.token),
      body: JSON.stringify(body),
    });

    if (res.ok) {
      const data = await res.json();
      return { success: true, sha: data.content?.sha, warning };
    } else {
      // 409 Conflict 발생 시 최신 SHA를 가져와 재시도(Last-Write-Wins)
      if (res.status === 409) {
        try {
          const getRes = await fetch(url, { headers: getHeaders(config.token) });
          if (getRes.ok) {
            const getData = await getRes.json();
            if (getData.sha) {
              body.sha = getData.sha;
              const retryRes = await fetch(url, {
                method: 'PUT',
                headers: getHeaders(config.token),
                body: JSON.stringify(body),
              });
              if (retryRes.ok) {
                const retryData = await retryRes.json();
                return { success: true, sha: retryData.content?.sha, warning };
              }
            }
          }
        } catch {
          // retry fallback
        }
      }
      const err = await res.json().catch(() => ({}));
      return { success: false, error: err.message, warning };
    }
  } catch (err: any) {
    return { success: false, error: err.message };
  }
}

// 2-2. 파일 삭제
export async function deleteFileFromGitHub(
  config: GitHubConfig,
  path: string,
  sha: string,
  commitMessage: string
): Promise<{ success: boolean; error?: string }> {
  try {
    const url = getContentsUrl(config, path);
    const res = await fetch(url, {
      method: 'DELETE',
      headers: getHeaders(config.token),
      body: JSON.stringify({
        message: commitMessage,
        sha,
        branch: config.branch || 'main',
      }),
    });
    return { success: res.ok };
  } catch (err: any) {
    return { success: false, error: err.message };
  }
}

// 첨부 원본 파일 경로 형식: attachments/<2자리>/<sha256>[.확장자]
const ATTACHMENT_FILE_RE = /^attachments\/[0-9a-f]{2}\/[0-9a-f]{64}(\.[a-z0-9]{1,8})?$/;
// 어떤 메모도 쓰지 않게 된 첨부의 '정리 대기' 목록 (7일 뒤 삭제)
const ORPHAN_LIST_PATH = `${ATTACHMENTS_DIR}/.orphans.json`;
const ORPHAN_GRACE_MS = 7 * 24 * 60 * 60 * 1000;

// 3. GitHub 전체 동기화 실행 (v2: 첨부 분리 + 동기화 1회 = 커밋 1개)
export async function syncWithGitHub(config: GitHubConfig): Promise<SyncSummary> {
  try {
    return await syncWithGitHubOnce(config);
  } catch (err) {
    if (err instanceof NonFastForwardError) {
      // 다른 기기가 그 사이 커밋했다면 최신 상태를 다시 받아 한 번 더 시도
      return await syncWithGitHubOnce(config);
    }
    throw err;
  }
}

function attachmentMetaForRemote(att: AttachmentItem, syncOriginalBackup: boolean): AttachmentItem {
  const {
    data: _data,
    previewHeadBase64: _preview,
    originalData,
    originalDate,
    blobRef: _blobRef,
    blobPath: _blobPath,
    deviceOnly: _deviceOnly,
    ...rest
  } = att;
  const meta = { ...rest, data: '' } as AttachmentItem;
  if (syncOriginalBackup && originalData && !isIdbBlobRef(originalData)) {
    meta.originalData = originalData;
    if (originalDate) meta.originalDate = originalDate;
  }
  return meta;
}

async function syncWithGitHubOnce(config: GitHubConfig): Promise<SyncSummary> {
  const summary: SyncSummary = {
    uploaded: 0,
    downloaded: 0,
    conflicts: 0,
    skippedLocalOnly: 0,
    timestamp: new Date().toISOString(),
    warnings: [],
    blocked: [],
    uploadedBytes: 0,
    commits: 0,
  };

  const addWarning = (msg: string) => {
    if (!summary.warnings!.includes(msg)) summary.warnings!.push(msg);
  };
  const addBlocked = (msg: string) => {
    if (!summary.blocked!.includes(msg)) summary.blocked!.push(msg);
  };

  if (!config.isConnected || !config.token) {
    throw new Error('GitHub 설정이 완료되지 않았습니다.');
  }

  const projects = await getAllProjects();
  const notes = await getAllNotes();

  const isChainLocalOnly = (projectId: string): boolean => {
    let curr = projects.find((p) => p.id === projectId);
    while (curr) {
      if (curr.isLocalOnly) return true;
      if (!curr.parentId) break;
      curr = projects.find((p) => p.id === curr?.parentId);
    }
    return false;
  };

  const notesDir = (config.notesDir || 'notes').replace(/^\/|\/$/g, '');

  // 1) 원격 브랜치 최신 커밋과 전체 파일 트리 가져오기 (빈 저장소면 초기 파일 1개 생성)
  let head = await getRemoteHead(config);
  if (!head) {
    console.log('원격 저장소가 비어 있는 신규 레포지토리입니다. 초기 동기화를 진행합니다.');
    const init = await uploadFileToGitHub(
      config,
      `${notesDir}/.folders.json`,
      JSON.stringify({ version: 2, updatedAt: new Date().toISOString(), projects: [], deletedProjectIds: [] }, null, 2),
      'Initialize MyMemo sync'
    );
    if (!init.success) {
      throw new Error('빈 저장소 초기화 실패: ' + (init.error || ''));
    }
    head = await getRemoteHead(config);
    if (!head) throw new Error('원격 저장소 브랜치를 찾지 못했습니다.');
  }

  const treeRes = await fetch(
    `https://api.github.com/repos/${config.owner}/${config.repo}/git/trees/${head.treeSha}?recursive=1`,
    { headers: getHeaders(config.token) }
  );
  if (!treeRes.ok) {
    throw new Error('원격 저장소 브랜치 트리 조회 실패: ' + (await treeRes.text()));
  }
  const treeData: { tree?: Array<{ path: string; sha: string; url: string; type: string }>; truncated?: boolean } =
    await treeRes.json();
  const allBlobs = (treeData.tree || []).filter((item) => item.type === 'blob');

  const remoteFiles: Array<{ path: string; sha: string; url: string }> = allBlobs.filter(
    (item) => item.path.startsWith(notesDir) && item.path.endsWith('.md')
  );
  const remoteFileMap = new Map(remoteFiles.map((f) => [f.path, f]));
  // 첨부 원본 파일만 (정리 대기 목록 같은 관리용 파일은 제외)
  const remoteAttachmentPaths = new Set(
    allBlobs.filter((item) => ATTACHMENT_FILE_RE.test(item.path)).map((item) => item.path)
  );
  const orphanListFile = allBlobs.find((item) => item.path === ORPHAN_LIST_PATH);

  const batch = new GitBatch(config, head, allBlobs.map((b) => b.path));
  let queuedAttachmentCount = 0;
  let downloadFailed = Boolean(treeData.truncated);
  const referencedAttachmentPaths = new Set<string>();
  const uploadedNoteIds = new Set<string>();

  // 커밋 성공 후에만 로컬 상태를 '동기화됨'으로 바꾸기 위한 후처리 목록
  const postCommitActions: Array<(blobShas: Map<string, string>) => Promise<void>> = [];

  // 1-1) 원격 폴더 구조(.folders.json) 동기화 (폴더 톰스톤 및 이름 변경 양방향 지원)
  const projectTombstones = await getDeletedProjects();
  const deletedProjIdSet = new Set(projectTombstones.map((t) => t.id));
  const deletedProjNameSet = new Set(projectTombstones.filter((t) => t.name).map((t) => t.name!));

  const foldersJsonFile = allBlobs.find((item) => item.path === `${notesDir}/.folders.json`);

  let remoteProjects: Project[] = [];
  let remoteDeletedIds: string[] = [];
  let remoteFoldersComparable: string | null = null;

  if (foldersJsonFile) {
    try {
      const foldersRes = await fetch(foldersJsonFile.url, { headers: getHeaders(config.token) });
      if (foldersRes.ok) {
        const foldersData = await foldersRes.json();
        const rawFolders = base64ToUtf8(foldersData.content);
        const parsedData = JSON.parse(rawFolders);
        if (Array.isArray(parsedData)) {
          remoteProjects = parsedData;
        } else if (parsedData && Array.isArray(parsedData.projects)) {
          remoteProjects = parsedData.projects;
          remoteDeletedIds = Array.isArray(parsedData.deletedProjectIds) ? parsedData.deletedProjectIds : [];
          remoteFoldersComparable = JSON.stringify({
            projects: parsedData.projects,
            deletedProjectIds: remoteDeletedIds,
          });
        }

        // 1) 원격에서 삭제된 폴더가 로컬에 남아있다면 로컬에서도 즉시 삭제!
        for (const delId of remoteDeletedIds) {
          deletedProjIdSet.add(delId);
          const localTarget = projects.find((p) => p.id === delId);
          if (localTarget) {
            await deleteProject(delId);
            const idx = projects.indexOf(localTarget);
            if (idx !== -1) projects.splice(idx, 1);
          }
        }

        // 2) 로컬에서 이미 삭제된 톰스톤 폴더는 원격 리스트에서도 배제
        remoteProjects = remoteProjects.filter((rp) => !deletedProjIdSet.has(rp.id) && !deletedProjNameSet.has(rp.name));

        // 3) 원격 폴더 반영 (원격이 로컬보다 명확히 더 최신일 때만 갱신 & 신규 폴더 추가)
        for (const rp of remoteProjects) {
          const localById = projects.find((p) => p.id === rp.id);
          if (localById) {
            const localTime = new Date(localById.updatedAt || localById.createdAt || 0).getTime();
            const remoteTime = new Date(rp.updatedAt || rp.createdAt || 0).getTime();

            // 원격이 로컬보다 명확하게 더 최신일 때만 로컬 내용을 덮어쓰기!
            if (remoteTime > localTime) {
              localById.name = rp.name;
              localById.parentId = rp.parentId;
              localById.order = rp.order;
              localById.updatedAt = rp.updatedAt;
              await saveProject(localById);
            }
          } else {
            // 이름과 상위 폴더가 같은 로컬 폴더가 있다면 ID 매핑 일치화
            const localByName = projects.find((p) => p.name === rp.name && (p.parentId || null) === (rp.parentId || null));
            if (!localByName) {
              await saveProject(rp);
              projects.push(rp);
            }
          }
        }
      }
    } catch (e) {
      console.warn('원격 폴더 구조 로드 실패:', e);
    }
  }

  // 1-2) 톰스톤(삭제 큐) 처리: 로컬에서 삭제된 파일들을 원격에서도 제거 (커밋에 포함)
  const tombstones = await getDeletedTombstones();
  const deletedSuccessTombstones: { id?: string; path?: string }[] = [];

  for (const t of tombstones) {
    let targetPath = t.path;
    let targetFile = t.path ? remoteFileMap.get(t.path) : undefined;

    if (!targetFile && t.id) {
      const idSuffix = `_${t.id.slice(-6)}.md`;
      for (const [p, f] of remoteFileMap.entries()) {
        if (p.endsWith(idSuffix)) {
          targetFile = f;
          targetPath = p;
          break;
        }
      }
    }

    if (targetFile && targetPath) {
      batch.delete(targetPath);
      remoteFileMap.delete(targetPath);
      deletedSuccessTombstones.push(t);
    } else {
      // 원격에도 이미 존재하지 않으면 처리 완료로 간주
      deletedSuccessTombstones.push(t);
    }
  }

  /**
   * 메모를 업로드용 .md로 변환하고, 원격에 없는 첨부만 커밋 대기열에 넣습니다.
   * 첨부 원본은 해시 이름의 별도 파일로, .md에는 참조만 남깁니다.
   */
  const prepareNoteUpload = async (
    note: Note,
    folderPath: string
  ): Promise<{ content: string; attPaths: Map<string, { data: string; path: string }> } | { error: string }> => {
    const remoteAtts: Record<string, AttachmentItem> = {};
    const attPaths = new Map<string, { data: string; path: string }>();
    const syncBackup = Boolean(config.syncOriginalBackup);

    for (const [id, att] of Object.entries(note.attachments || {})) {
      if (!att) continue;
      const meta = attachmentMetaForRemote(att, syncBackup);

      if (!att.data) {
        // 다른 기기 전용 첨부 등 내용이 없는 항목은 메타만 유지
        remoteAtts[id] = att.deviceOnly ? { ...meta, deviceOnly: true } : meta;
        continue;
      }

      let hash: string | null = null;
      let ext = attachmentExt(att.name);
      let bytes: Uint8Array | null = null;

      const shaKey = isIdbBlobRef(att.data) ? parseSha256BlobKey(getIdbBlobKey(att.data)) : null;
      if (shaKey) {
        // 해시 키는 내용이 고정되어 있으므로 다시 계산할 필요 없음
        hash = shaKey.hash;
        ext = shaKey.ext;
      } else {
        try {
          bytes = await resolveBytesFromDataOrUrl(att.data);
        } catch (e: any) {
          return { error: `메모 '${note.title}'의 첨부 '${att.name}' 데이터를 읽지 못해 동기화를 건너뜁니다. (${e?.message || e})` };
        }
        if (bytes.length >= DEVICE_ONLY_ATTACHMENT_BYTES) {
          remoteAtts[id] = { ...meta, size: bytes.length, deviceOnly: true };
          addWarning(
            `첨부 '${att.name}'(${(bytes.length / 1024 / 1024).toFixed(1)}MB)는 GitHub 한도 때문에 이 기기에만 보관됩니다. 메모 글자는 정상 동기화됩니다.`
          );
          continue;
        }
        hash = await sha256Hex(bytes);
      }

      const path = attachmentBlobPath(hash, ext);
      referencedAttachmentPaths.add(path);
      attPaths.set(id, { data: att.data, path });

      if (!remoteAttachmentPaths.has(path) && !batch.hasPut(path)) {
        if (!bytes) {
          const localBlob = await getAttachmentBlob(getIdbBlobKey(att.data));
          if (localBlob) bytes = new Uint8Array(await localBlob.arrayBuffer());
        }
        if (bytes) {
          batch.putBase64(path, bytesToBase64(bytes), bytes.length);
          queuedAttachmentCount++;
        } else {
          addWarning(`첨부 '${att.name}'의 원본을 이 기기에서 찾지 못해 참조만 유지합니다.`);
        }
      }

      remoteAtts[id] = { ...meta, size: bytes ? bytes.length : att.size, blobRef: hash, blobPath: path };
    }

    const content = serializeNoteToMarkdown({ ...note, attachments: remoteAtts }, folderPath, syncBackup);
    const sizeMb = new Blob([content]).size / (1024 * 1024);
    if (sizeMb >= 100) {
      return { error: `메모 '${note.title}' 크기가 ${sizeMb.toFixed(1)}MB로 GitHub 단일 파일 한도(100MB)를 초과하여 동기화가 차단되었습니다.` };
    }
    if (sizeMb >= 50) {
      addWarning(`메모 '${note.title}' 크기(${sizeMb.toFixed(1)}MB)가 50MB를 넘었습니다. (원본 백업 동기화 설정 확인)`);
    }
    return { content, attPaths };
  };

  /** 메모 업로드를 커밋 대기열에 넣고, 커밋 성공 후 로컬 상태를 갱신하도록 예약 */
  const queueNoteUpload = async (note: Note, folderPath: string, targetPath: string): Promise<boolean> => {
    const prepared = await prepareNoteUpload(note, folderPath);
    if ('error' in prepared) {
      addBlocked(prepared.error);
      return false;
    }
    batch.putText(targetPath, prepared.content);
    uploadedNoteIds.add(note.id);
    summary.uploaded++;

    const uploadedUpdatedAt = note.updatedAt;
    postCommitActions.push(async (blobShas) => {
      const sha = blobShas.get(targetPath);
      const fresh = (await getNoteById(note.id)) || note;
      fresh.githubSha = sha;
      fresh.githubPath = targetPath;
      fresh.githubFormat = 2;
      if (fresh.attachments) {
        for (const [id, info] of prepared.attPaths.entries()) {
          const a = fresh.attachments[id];
          if (a && a.data === info.data) {
            fresh.attachments[id] = { ...a, blobPath: info.path, blobRef: undefined };
          }
        }
      }
      // 동기화 도중 사용자가 또 수정했다면 '대기' 상태를 유지하여 다음 동기화에서 올림
      if (fresh.updatedAt === uploadedUpdatedAt && fresh.syncStatus !== 'local_only') {
        fresh.syncStatus = 'synced';
      }
      await saveNote(fresh);
    });
    return true;
  };

  const sanitizeFolderName = (name: string) => name.replace(/[\/\\:*?"<>|]/g, '_');

  /** 원격 폴더 경로(예: '공부/GitHub')에 해당하는 로컬 폴더 id를 찾고, 없으면 만듭니다. 삭제된 폴더명이면 null */
  const resolveProjectIdForSegments = async (segments: string[]): Promise<string | null> => {
    let parentId: string | null = null;
    for (const segName of segments) {
      let found = projects.find(
        (p) => (p.name === segName || sanitizeFolderName(p.name) === segName) && (p.parentId || null) === parentId
      );
      if (!found) {
        if (deletedProjNameSet.has(segName)) return null;
        found = {
          id: `proj-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          name: segName,
          parentId: parentId,
          isLocalOnly: false,
          createdAt: new Date().toISOString(),
        };
        await saveProject(found);
        projects.push(found);
      }
      parentId = found.id;
    }
    return parentId;
  };

  /** 폴더 경로에 해당하는 기존 로컬 폴더 id (만들지 않음, 없으면 null) */
  const findExistingProjectIdForSegments = (segments: string[]): string | null => {
    let parentId: string | null = null;
    for (const segName of segments) {
      const found = projects.find(
        (p) => (p.name === segName || sanitizeFolderName(p.name) === segName) && (p.parentId || null) === parentId
      );
      if (!found) return null;
      parentId = found.id;
    }
    return parentId;
  };

  /** 원격 메모의 폴더 경로 (frontmatter folder 우선, 없으면 파일 경로에서 계산) */
  const remoteFolderSegments = (parsed: ReturnType<typeof parseMarkdownToNote>, path: string): string[] => {
    const fromFm = (parsed.folder || '').replace(/\\"/g, '"').split('/').filter(Boolean);
    if (fromFm.length > 0) return fromFm;
    const segs = path.slice(notesDir.length).replace(/^\//, '').split('/');
    segs.pop();
    return segs.filter(Boolean);
  };

  /**
   * 다른 기기에서 폴더를 옮긴 메모라면 이 기기에서도 같은 폴더로 옮깁니다.
   * (기기 전용 폴더의 메모는 건드리지 않음, 폴더를 확정할 수 없으면 그대로 둠)
   */
  const applyRemoteFolder = async (target: Note, parsed: ReturnType<typeof parseMarkdownToNote>, path: string) => {
    if (target.isLocalOnly || isChainLocalOnly(target.projectId)) return;
    const segments = remoteFolderSegments(parsed, path);
    if (segments.length === 0) return;
    const remoteFolderPath = segments.join('/');
    if (getProjectFolderPath(target.projectId, projects) === remoteFolderPath) return;
    // '기타'는 폴더를 찾지 못한 메모의 표시용 경로이므로 실제 폴더가 없으면 이동하지 않음
    if (remoteFolderPath === '기타' && !projects.some((p) => !p.parentId && p.name === '기타')) return;
    const newProjectId = await resolveProjectIdForSegments(segments);
    if (newProjectId && !isChainLocalOnly(newProjectId)) {
      target.projectId = newProjectId;
    }
  };

  /**
   * 동기화를 시작한 뒤 사용자가 이 메모를 또 고쳤는지(또는 지웠는지) 확인합니다.
   * 고쳤다면 동기화 시작 때 읽어 둔 예전 내용으로 덮어쓰면 안 됩니다.
   */
  const changedDuringSync = async (snapshot: Note): Promise<boolean> => {
    const fresh = await getNoteById(snapshot.id);
    if (!fresh) return true;
    return (
      fresh.updatedAt !== snapshot.updatedAt ||
      fresh.syncStatus !== snapshot.syncStatus ||
      fresh.projectId !== snapshot.projectId ||
      fresh.content !== snapshot.content
    );
  };

  /** 원격 메모 내용을 로컬 메모에 반영 (첨부는 해시 참조를 이 기기용으로 변환) */
  const applyRemoteToNote = async (
    target: Note,
    parsed: ReturnType<typeof parseMarkdownToNote>,
    sha: string,
    path: string,
    withTitle: boolean = true
  ) => {
    // 첨부 다운로드가 오래 걸릴 수 있으므로 먼저 받아 두고, 저장 직전에 사용자가 그 사이 고쳤는지 확인
    const materialized = await materializeRemoteAttachments(config, parsed.attachments, target.attachments);
    if (await changedDuringSync(target)) {
      // 동기화 도중 이 기기에서 또 수정됨 → 덮어쓰지 않음 (수정본은 '대기' 상태라 다음 동기화에서 최신 쪽으로 처리)
      return;
    }
    if (withTitle) target.title = parsed.title || target.title;
    await applyRemoteFolder(target, parsed, path);
    target.content = parsed.content;
    target.attachments = materialized;
    target.githubSha = sha;
    target.githubPath = path;
    target.githubFormat = parsed.format === '2' ? 2 : undefined;
    target.updatedAt = parsed.updatedAt || new Date().toISOString();
    target.syncStatus = 'synced';
    await saveNote(target);
    summary.downloaded++;
  };

  const fetchRemoteNote = async (url: string) => {
    const fileRes = await fetch(url, { headers: getHeaders(config.token) });
    if (!fileRes.ok) {
      downloadFailed = true;
      return null;
    }
    const fileData = await fileRes.json();
    return parseMarkdownToNote(base64ToUtf8(fileData.content));
  };

  // 2) 로컬 메모와 원격 메모 간 양방향 동기화 (업로드 및 원격 변경사항 다운로드)
  for (const note of notes) {
    if (note.isLocalOnly || isChainLocalOnly(note.projectId)) {
      summary.skippedLocalOnly++;
      continue;
    }

    const folderPath = getProjectFolderPath(note.projectId, projects);
    const safeTitle = (note.title || '제목없음').replace(/[\/\\:*?"<>|]/g, '_');
    const expectedPath = `${notesDir}/${folderPath}/${safeTitle}_${note.id.slice(-6)}.md`;
    const idSuffix = `_${note.id.slice(-6)}.md`;
    const legacyPath = `${notesDir}/${folderPath}/${safeTitle}.md`;

    // 1. 해당 로컬 메모와 일치하는 원격 파일 찾기 (경로, ID 접미사, 또는 레거시 경로 기준)
    let remoteFile = remoteFileMap.get(expectedPath);
    let remotePath = expectedPath;

    if (!remoteFile && note.githubPath && remoteFileMap.has(note.githubPath)) {
      remoteFile = remoteFileMap.get(note.githubPath);
      remotePath = note.githubPath;
    }

    if (!remoteFile) {
      for (const [p, f] of remoteFileMap.entries()) {
        if (p.endsWith(idSuffix)) {
          remoteFile = f;
          remotePath = p;
          break;
        }
      }
    }

    if (!remoteFile && !note.githubPath && remoteFileMap.has(legacyPath)) {
      remoteFile = remoteFileMap.get(legacyPath);
      remotePath = legacyPath;
    }

    if (remoteFile) {
      // 3단계의 '신규 파일 다운로드'에서 중복 처리되지 않도록 맵에서 제거
      remoteFileMap.delete(remotePath);
      if (note.githubPath && note.githubPath !== remotePath) {
        remoteFileMap.delete(note.githubPath);
      }
      if (remoteFileMap.has(legacyPath)) {
        // 구버전 파일이 원격에 따로 남아있다면 정리하여 좀비 방지
        batch.delete(legacyPath);
        remoteFileMap.delete(legacyPath);
      }

      const isRemoteChanged = note.githubSha !== remoteFile.sha;
      const isLocalPending = note.syncStatus === 'pending';

      if (!isLocalPending && isRemoteChanged) {
        // [경우 A] 다른 기기에서 수정되어 원격이 바뀐 경우: 원격 최신 내용을 받아 로컬에 반영
        const parsed = await fetchRemoteNote(remoteFile.url);
        if (parsed) {
          await applyRemoteToNote(note, parsed, remoteFile.sha, remotePath);
        }
      } else if (isLocalPending && !isRemoteChanged) {
        // [경우 B] 로컬에서만 수정된 경우: 업로드 (경로가 바뀌었으면 이전 파일 정리)
        if (remotePath !== expectedPath) {
          batch.delete(remotePath);
        }
        await queueNoteUpload(note, folderPath, expectedPath);
      } else if (!isLocalPending && !isRemoteChanged && remotePath !== expectedPath) {
        // [경우 D] 이 기기에서 수정하지 않았는데 원격 경로와 이 기기의 경로가 다른 경우
        const remoteSegs = remotePath.slice(notesDir.length).replace(/^\//, '').split('/');
        const remoteFileName = remoteSegs.pop() || '';
        const remoteFolderId = findExistingProjectIdForSegments(remoteSegs.filter(Boolean));
        const sameTitleFile = remoteFileName === expectedPath.split('/').pop();
        if (remoteFolderId && remoteFolderId !== note.projectId && sameTitleFile && !isChainLocalOnly(remoteFolderId)) {
          if (await changedDuringSync(note)) continue;
          // D-1) 원격 폴더가 이 기기에도 그대로 있으면, 다른 기기에서 메모를 옮긴 것 → 이 기기도 원격 폴더로 맞춤
          //      (예전 버전에서 폴더 이동이 다른 기기에 반영되지 않아 기기마다 다른 폴더에 보이던 문제 복구)
          note.projectId = remoteFolderId;
          note.githubPath = remotePath;
          note.syncStatus = 'synced';
          await saveNote(note);
          summary.downloaded++;
        } else {
          // D-2) 이 기기에서 폴더 이름을 바꾸거나 폴더를 옮겨 경로가 바뀐 경우 → 원격 파일도 새 경로로 이동
          batch.delete(remotePath);
          await queueNoteUpload(note, folderPath, expectedPath);
        }
      } else if (isLocalPending && isRemoteChanged) {
        // [경우 C] 양쪽에서 동시에 수정된 경우: 더 최신 쪽 반영
        const parsed = await fetchRemoteNote(remoteFile.url);
        if (parsed) {
          const localTime = new Date(note.updatedAt).getTime();
          const remoteTime = new Date(parsed.updatedAt || 0).getTime();

          if (localTime >= remoteTime) {
            if (remotePath !== expectedPath) {
              batch.delete(remotePath);
            }
            await queueNoteUpload(note, folderPath, expectedPath);
          } else {
            await applyRemoteToNote(note, parsed, remoteFile.sha, remotePath);
          }
        }
      } else if (note.syncStatus !== 'synced' || note.githubPath !== remotePath) {
        if (!(await changedDuringSync(note))) {
          note.syncStatus = 'synced';
          note.githubPath = remotePath;
          await saveNote(note);
        }
      }
    } else {
      // [경우 E] 원격에 해당 파일이 없는 경우
      const isRecentlyModified = Date.now() - new Date(note.updatedAt).getTime() < 5 * 60 * 1000;

      if (note.syncStatus === 'pending' || !note.githubPath || isRecentlyModified) {
        // 새로 작성되었거나 최근 5분 내 수정된 로컬 메모는 원격에 생성
        await queueNoteUpload(note, folderPath, expectedPath);
      } else {
        // 다른 기기에서 삭제되어 원격에서 사라진 경우 로컬에서도 삭제 반영 (동기화 도중 고친 메모는 지우지 않음)
        if (!(await changedDuringSync(note))) {
          await deleteNote(note.id);
        }
      }
    }
  }

  // 3) 원격에만 있고 로컬에 없는 신규 파일들을 다운로드
  for (const [path, remoteFile] of remoteFileMap.entries()) {
    const parsed = await fetchRemoteNote(remoteFile.url);
    if (!parsed) continue;

    // 로컬 톰스톤(삭제 기록)에 있는 메모인지 확인
    const isDeletedLocally = tombstones.some(
      (t) => (parsed.id && t.id === parsed.id) ||
             (t.path && t.path === path) ||
             (t.id && path.endsWith(`_${t.id.slice(-6)}.md`))
    );
    if (isDeletedLocally) {
      batch.delete(path);
      deletedSuccessTombstones.push({ id: parsed.id, path });
      continue;
    }

    // 로컬에 이미 같은 ID의 메모가 있다면 타임스탬프 비교 갱신
    const existingLocalNote = parsed.id ? notes.find((n) => n.id === parsed.id) : null;
    if (existingLocalNote) {
      const localTime = new Date(existingLocalNote.updatedAt || 0).getTime();
      const remoteTime = new Date(parsed.updatedAt || 0).getTime();

      if (remoteTime > localTime) {
        await applyRemoteToNote(existingLocalNote, parsed, remoteFile.sha, path);
      } else if (existingLocalNote.githubPath && existingLocalNote.githubPath !== path) {
        // 로컬이 더 최신이면 이전 경로의 원격 잔여 파일 정리
        batch.delete(path);
      }
      continue;
    }

    // 레거시(frontmatter에 id가 없는 구버전 파일)에 한해서만 제목 기반 매칭
    if (!parsed.id) {
      const relativePath = path.slice(notesDir.length).replace(/^\//, '');
      const segments = relativePath.split('/');
      const remoteFileName = segments.pop()?.replace('.md', '') || '';
      const cleanRemoteTitle = (parsed.title || remoteFileName).replace(/_\w{6}$/, '');

      const existingByTitle = notes.find((n) => {
        const nTitleClean = n.title.replace(/_\w{6}$/, '');
        return nTitleClean === cleanRemoteTitle;
      });

      if (existingByTitle) {
        const localTime = new Date(existingByTitle.updatedAt || 0).getTime();
        const remoteTime = new Date(parsed.updatedAt || 0).getTime();

        if (remoteTime > localTime) {
          await applyRemoteToNote(existingByTitle, parsed, remoteFile.sha, path, false);
        } else {
          batch.delete(path);
        }
        continue;
      }
    }

    const folderSegments = remoteFolderSegments(parsed, path);
    if (folderSegments.length === 0) {
      folderSegments.push('빠른 메모');
    }
    const parentId = await resolveProjectIdForSegments(folderSegments);

    const targetProjectId = parentId || 'proj-default';

    const newNote: Note = {
      id: parsed.id || `note-${Date.now()}`,
      projectId: targetProjectId,
      title: parsed.title || path.split('/').pop()?.replace('.md', '') || '제목 없음',
      content: parsed.content,
      attachments: await materializeRemoteAttachments(config, parsed.attachments, undefined),
      isLocalOnly: false,
      githubSha: remoteFile.sha,
      githubPath: path,
      githubFormat: parsed.format === '2' ? 2 : undefined,
      syncStatus: 'synced',
      createdAt: parsed.createdAt || new Date().toISOString(),
      updatedAt: parsed.updatedAt || new Date().toISOString(),
    };

    await saveNote(newNote);
    summary.downloaded++;
  }

  // 4) 폴더 구조(.folders.json): 내용이 실제로 바뀐 경우에만 커밋에 포함
  const allDeletedIds = Array.from(new Set([...remoteDeletedIds, ...deletedProjIdSet]));
  const syncableProjects = projects.filter((p) => !p.isLocalOnly && !deletedProjIdSet.has(p.id));
  const localFoldersComparable = JSON.stringify({ projects: syncableProjects, deletedProjectIds: allDeletedIds });
  if (localFoldersComparable !== remoteFoldersComparable) {
    batch.putText(
      `${notesDir}/.folders.json`,
      JSON.stringify(
        {
          version: 2,
          updatedAt: new Date().toISOString(),
          projects: syncableProjects,
          deletedProjectIds: allDeletedIds,
        },
        null,
        2
      )
    );
  }

  // 5) 어떤 메모도 참조하지 않는 첨부 파일 정리 (원격 메모를 모두 정상 확인한 경우에만)
  let removedAttachmentCount = 0;
  if (!downloadFailed && remoteAttachmentPaths.size > 0) {
    const finalNotes = await getAllNotes();
    for (const n of finalNotes) {
      // 이번에 올리는 메모는 업로드 준비 때 계산한 참조가 최종 원격 상태이므로 로컬 기록(blobPath)은 보지 않음
      const isUploadedNow = uploadedNoteIds.has(n.id);
      for (const a of Object.values(n.attachments || {})) {
        if (!a) continue;
        if (a.blobPath && !isUploadedNow) referencedAttachmentPaths.add(a.blobPath);
        if (a.data && isIdbBlobRef(a.data)) {
          const parsedKey = parseSha256BlobKey(getIdbBlobKey(a.data));
          if (parsedKey) referencedAttachmentPaths.add(parsedKey.path);
        }
      }
    }
    // 바로 지우지 않고 '정리 대기' 목록에 올려 두었다가 7일이 지나면 지움.
    // 아직 동기화하지 않은 다른 기기가 예전 버전 메모를 열 때 파일이 없어(404) 못 여는 일을 막기 위함.
    let prevOrphans: Record<string, string> = {};
    if (orphanListFile) {
      try {
        const res = await fetch(orphanListFile.url, { headers: getHeaders(config.token) });
        if (res.ok) {
          const parsedList = JSON.parse(base64ToUtf8((await res.json()).content));
          if (parsedList && typeof parsedList === 'object' && parsedList.orphans) prevOrphans = parsedList.orphans;
        }
      } catch (e) {
        console.warn('첨부 정리 대기 목록 로드 실패:', e);
      }
    }
    const nowMs = Date.now();
    const nextOrphans: Record<string, string> = {};
    for (const p of remoteAttachmentPaths) {
      if (referencedAttachmentPaths.has(p) || batch.hasPut(p)) continue;
      const since = prevOrphans[p];
      const sinceMs = since ? new Date(since).getTime() : NaN;
      if (!isNaN(sinceMs) && nowMs - sinceMs >= ORPHAN_GRACE_MS) {
        batch.delete(p);
        removedAttachmentCount++;
      } else {
        nextOrphans[p] = since && !isNaN(sinceMs) ? since : new Date(nowMs).toISOString();
      }
    }
    const prevKeys = Object.keys(prevOrphans).sort().join('\n');
    const nextKeys = Object.keys(nextOrphans).sort().join('\n');
    if (prevKeys !== nextKeys) {
      if (Object.keys(nextOrphans).length > 0) {
        batch.putText(ORPHAN_LIST_PATH, JSON.stringify({ version: 1, orphans: nextOrphans }, null, 2));
      } else if (orphanListFile) {
        batch.delete(ORPHAN_LIST_PATH);
      }
    }
  }

  // 6) 모든 변경을 커밋 하나로 반영
  if (!batch.isEmpty()) {
    summary.uploadedBytes = batch.pendingUploadBytes;
    const parts = [`메모 ${summary.uploaded}개`];
    if (queuedAttachmentCount > 0) parts.push(`첨부 ${queuedAttachmentCount}개`);
    if (removedAttachmentCount > 0) parts.push(`미사용 첨부 정리 ${removedAttachmentCount}개`);
    const result = await batch.commit(`MyMemo 동기화: ${parts.join(', ')}`);
    if (result) {
      summary.commits = 1;
      for (const action of postCommitActions) {
        await action(result.blobShas);
      }
    }
  }

  // 성공적으로 처리된 톰스톤 정리 (커밋까지 끝난 뒤)
  if (deletedSuccessTombstones.length > 0) {
    await clearDeletedTombstones(deletedSuccessTombstones);
  }

  return summary;
}
