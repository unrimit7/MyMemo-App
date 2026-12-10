import type { GitHubConfig } from '../types';

/**
 * GitHub Git Data API로 여러 파일 변경(추가/수정/삭제)을 모아 커밋 하나로 반영합니다.
 * 순서: blob 생성 → tree 생성(base_tree 기준) → commit 생성 → 브랜치 ref 이동(fast-forward만 허용).
 * ref 이동 전에 실패하면 브랜치는 그대로이므로 저장소가 반쯤 바뀐 상태로 남지 않습니다.
 */

export class NonFastForwardError extends Error {
  constructor() {
    super('다른 기기가 먼저 GitHub에 반영했습니다. 최신 상태를 다시 받아 재시도합니다.');
    this.name = 'NonFastForwardError';
  }
}

type PendingPut =
  | { kind: 'text'; content: string }
  | { kind: 'base64'; content: string; bytes: number }
  | { kind: 'sha'; sha: string };

function apiBase(config: GitHubConfig): string {
  return `https://api.github.com/repos/${config.owner}/${config.repo}`;
}

function headers(token: string) {
  return {
    Authorization: `token ${token}`,
    Accept: 'application/vnd.github.v3+json',
    'Content-Type': 'application/json',
  };
}

async function apiJson(config: GitHubConfig, method: string, path: string, body?: unknown): Promise<{ ok: boolean; status: number; data: any }> {
  const res = await fetch(`${apiBase(config)}${path}`, {
    method,
    headers: headers(config.token),
    body: body === undefined ? undefined : JSON.stringify(body),
  });
  const data = await res.json().catch(() => ({}));
  return { ok: res.ok, status: res.status, data };
}

export interface RemoteHead {
  commitSha: string;
  treeSha: string;
}

/** 브랜치의 최신 커밋/트리 조회. 비어있는 저장소면 null */
export async function getRemoteHead(config: GitHubConfig): Promise<RemoteHead | null> {
  const branch = config.branch || 'main';
  const ref = await apiJson(config, 'GET', `/git/ref/heads/${encodeURIComponent(branch)}`);
  if (!ref.ok) {
    if (ref.status === 404 || ref.status === 409) return null;
    throw new Error(`브랜치 조회 실패 (${ref.status}): ${ref.data?.message || ''}`);
  }
  const commitSha: string = ref.data?.object?.sha;
  const commit = await apiJson(config, 'GET', `/git/commits/${commitSha}`);
  if (!commit.ok) {
    throw new Error(`커밋 조회 실패 (${commit.status}): ${commit.data?.message || ''}`);
  }
  return { commitSha, treeSha: commit.data?.tree?.sha };
}

export class GitBatch {
  private puts = new Map<string, PendingPut>();
  private deletes = new Set<string>();
  private config: GitHubConfig;
  private head: RemoteHead;
  private existingPaths: Set<string>;

  constructor(config: GitHubConfig, head: RemoteHead, existingPaths: Iterable<string>) {
    this.config = config;
    this.head = head;
    this.existingPaths = new Set(existingPaths);
  }

  putText(path: string, content: string): void {
    this.deletes.delete(path);
    this.puts.set(path, { kind: 'text', content });
  }

  putBase64(path: string, base64: string, rawBytes: number): void {
    this.deletes.delete(path);
    this.puts.set(path, { kind: 'base64', content: base64, bytes: rawBytes });
  }

  hasPut(path: string): boolean {
    return this.puts.has(path);
  }

  delete(path: string): void {
    this.puts.delete(path);
    // 원격에 실제로 있는 파일만 삭제 항목으로 넣음 (없는 경로 삭제는 tree API 오류 유발)
    if (this.existingPaths.has(path)) {
      this.deletes.add(path);
    }
  }

  isEmpty(): boolean {
    return this.puts.size === 0 && this.deletes.size === 0;
  }

  get pendingUploadBytes(): number {
    let total = 0;
    for (const p of this.puts.values()) {
      if (p.kind === 'text') total += new Blob([p.content]).size;
      else if (p.kind === 'base64') total += p.bytes;
    }
    return total;
  }

  /**
   * 변경 사항을 커밋 하나로 반영합니다. 성공 시 경로별 blob SHA를 돌려줍니다.
   * 다른 기기가 먼저 커밋했다면 NonFastForwardError를 던집니다.
   */
  async commit(message: string): Promise<{ blobShas: Map<string, string>; commitSha: string } | null> {
    if (this.isEmpty()) return null;
    const blobShas = new Map<string, string>();

    for (const [path, put] of this.puts.entries()) {
      if (put.kind === 'sha') {
        blobShas.set(path, put.sha);
        continue;
      }
      const res = await apiJson(this.config, 'POST', '/git/blobs', {
        content: put.content,
        encoding: put.kind === 'text' ? 'utf-8' : 'base64',
      });
      if (!res.ok || !res.data?.sha) {
        throw new Error(`파일 업로드 실패 (${res.status}) ${path}: ${res.data?.message || ''}`);
      }
      blobShas.set(path, res.data.sha);
    }

    const treeEntries: Array<{ path: string; mode: string; type: string; sha: string | null }> = [];
    for (const [path, sha] of blobShas.entries()) {
      treeEntries.push({ path, mode: '100644', type: 'blob', sha });
    }
    for (const path of this.deletes) {
      treeEntries.push({ path, mode: '100644', type: 'blob', sha: null });
    }

    const tree = await apiJson(this.config, 'POST', '/git/trees', {
      base_tree: this.head.treeSha,
      tree: treeEntries,
    });
    if (!tree.ok || !tree.data?.sha) {
      throw new Error(`트리 생성 실패 (${tree.status}): ${tree.data?.message || ''}`);
    }

    const commit = await apiJson(this.config, 'POST', '/git/commits', {
      message,
      tree: tree.data.sha,
      parents: [this.head.commitSha],
    });
    if (!commit.ok || !commit.data?.sha) {
      throw new Error(`커밋 생성 실패 (${commit.status}): ${commit.data?.message || ''}`);
    }

    const branch = this.config.branch || 'main';
    const ref = await apiJson(this.config, 'PATCH', `/git/refs/heads/${encodeURIComponent(branch)}`, {
      sha: commit.data.sha,
      force: false,
    });
    if (!ref.ok) {
      if (ref.status === 422 || ref.status === 409) {
        throw new NonFastForwardError();
      }
      throw new Error(`브랜치 갱신 실패 (${ref.status}): ${ref.data?.message || ''}`);
    }

    return { blobShas, commitSha: commit.data.sha };
  }
}

/**
 * 저장소 기록 비우기: 현재 브랜치의 파일 트리(현재 메모와 첨부)만 담은 '부모 없는 커밋'을 만들고 브랜치를 그것으로 강제 교체합니다.
 * 파일 내용(blob)과 경로는 그대로라 다른 기기의 메모 SHA 비교에 영향이 없습니다.
 * 직전에 다른 기기가 커밋했다면(브랜치가 바뀌었다면) 그 내용을 지우지 않도록 중단합니다.
 */
export async function replaceHistoryWithSnapshot(config: GitHubConfig, expectedHead: RemoteHead, message: string): Promise<string> {
  const commit = await apiJson(config, 'POST', '/git/commits', {
    message,
    tree: expectedHead.treeSha,
    parents: [],
  });
  if (!commit.ok || !commit.data?.sha) {
    throw new Error(`정리 커밋 생성 실패 (${commit.status}): ${commit.data?.message || ''}`);
  }
  const latest = await getRemoteHead(config);
  if (!latest || latest.commitSha !== expectedHead.commitSha) {
    throw new NonFastForwardError();
  }
  const branch = config.branch || 'main';
  const ref = await apiJson(config, 'PATCH', `/git/refs/heads/${encodeURIComponent(branch)}`, {
    sha: commit.data.sha,
    force: true,
  });
  if (!ref.ok) {
    throw new Error(`브랜치 교체 실패 (${ref.status}): ${ref.data?.message || ''}`);
  }
  return commit.data.sha;
}
