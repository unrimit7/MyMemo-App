import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { createHash } from 'node:crypto';
import type { AttachmentItem, GitHubConfig, Note, Project } from '../src/types';

// ---- 메모리 DB (IndexedDB 대체) ----
const mem = vi.hoisted(() => ({
  notes: new Map<string, any>(),
  projects: new Map<string, any>(),
  blobs: new Map<string, Blob>(),
  tombstones: [] as any[],
  config: null as any,
}));

vi.mock('../src/services/db', () => ({
  getAllNotes: async () => Array.from(mem.notes.values()).map((n) => structuredClone(n)),
  getNoteById: async (id: string) => (mem.notes.has(id) ? structuredClone(mem.notes.get(id)) : undefined),
  saveNote: async (n: any) => {
    mem.notes.set(n.id, structuredClone(n));
  },
  deleteNote: async (id: string) => {
    mem.notes.delete(id);
  },
  getAllProjects: async () => Array.from(mem.projects.values()).map((p) => structuredClone(p)),
  saveProject: async (p: any) => {
    mem.projects.set(p.id, structuredClone(p));
  },
  deleteProject: async (id: string) => {
    mem.projects.delete(id);
  },
  getDeletedTombstones: async () => mem.tombstones.slice(),
  clearDeletedTombstones: async () => {
    mem.tombstones = [];
  },
  getDeletedProjects: async () => [],
  getAttachmentBlob: async (key: string) => mem.blobs.get(key),
  saveAttachmentBlob: async (key: string, blob: Blob) => {
    mem.blobs.set(key, blob);
  },
  getGitHubConfig: async () => mem.config,
}));

import { syncWithGitHub, serializeNoteToMarkdown, parseMarkdownToNote, resetGitHubHistory } from '../src/services/github';
import { resolveBytesFromDataOrUrl } from '../src/utils/attachmentStorage';

// ---- 가짜 GitHub (Git Data API + Contents API 일부) ----
type Repo = {
  files: Map<string, Uint8Array>; // 현재 브랜치 상태
  blobs: Map<string, Uint8Array>;
  trees: Map<string, Map<string, string>>; // treeSha -> path -> blobSha
  commits: Map<string, { tree: string; parent?: string; message: string }>;
  head: string | null;
  commitCount: number;
  blobPosts: number;
  postedBlobBytes: number;
};

function gitBlobSha(bytes: Uint8Array): string {
  return createHash('sha1').update(Buffer.concat([Buffer.from(`blob ${bytes.length}\0`), Buffer.from(bytes)])).digest('hex');
}

let repo: Repo;
let treeCounter = 0;
let commitCounter = 0;

function newRepo(): Repo {
  return {
    files: new Map(),
    blobs: new Map(),
    trees: new Map(),
    commits: new Map(),
    head: null,
    commitCount: 0,
    blobPosts: 0,
    postedBlobBytes: 0,
  };
}

function headTree(): Map<string, string> {
  if (!repo.head) return new Map();
  return repo.trees.get(repo.commits.get(repo.head)!.tree)!;
}

function json(data: unknown, status = 200) {
  return new Response(JSON.stringify(data), { status, headers: { 'Content-Type': 'application/json' } });
}

const BASE = 'https://api.github.com/repos/me/memo';

async function fakeFetch(input: any, init?: any): Promise<Response> {
  const url = String(input);
  const method = (init?.method || 'GET').toUpperCase();
  const body = init?.body ? JSON.parse(init.body) : undefined;
  const u = new URL(url);
  const path = u.pathname.replace('/repos/me/memo', '');

  if (method === 'GET' && path === '/git/ref/heads/main') {
    if (!repo.head) return json({ message: 'Git Repository is empty.' }, 409);
    return json({ object: { sha: repo.head } });
  }
  if (method === 'GET' && path.startsWith('/git/commits/')) {
    const c = repo.commits.get(path.split('/').pop()!);
    return c ? json({ tree: { sha: c.tree } }) : json({}, 404);
  }
  if (method === 'GET' && path.startsWith('/git/trees/')) {
    const t = repo.trees.get(path.split('/').pop()!);
    if (!t) return json({}, 404);
    return json({
      tree: Array.from(t.entries()).map(([p, sha]) => ({ path: p, sha, type: 'blob', url: `${BASE}/git/blobs/${sha}` })),
    });
  }
  if (method === 'GET' && path.startsWith('/git/blobs/')) {
    const b = repo.blobs.get(path.split('/').pop()!);
    return b ? json({ content: Buffer.from(b).toString('base64'), encoding: 'base64' }) : json({}, 404);
  }
  if (method === 'POST' && path === '/git/blobs') {
    const bytes = body.encoding === 'base64' ? new Uint8Array(Buffer.from(body.content, 'base64')) : new TextEncoder().encode(body.content);
    const sha = gitBlobSha(bytes);
    repo.blobs.set(sha, bytes);
    repo.blobPosts++;
    repo.postedBlobBytes += bytes.length;
    return json({ sha }, 201);
  }
  if (method === 'POST' && path === '/git/trees') {
    const base = new Map(repo.trees.get(body.base_tree) || new Map());
    for (const e of body.tree) {
      if (e.sha === null) base.delete(e.path);
      else base.set(e.path, e.sha);
    }
    const sha = `tree${++treeCounter}`;
    repo.trees.set(sha, base);
    return json({ sha }, 201);
  }
  if (method === 'POST' && path === '/git/commits') {
    const sha = `commit${++commitCounter}`;
    repo.commits.set(sha, { tree: body.tree, parent: body.parents?.[0], message: body.message });
    return json({ sha }, 201);
  }
  if (method === 'PATCH' && path === '/git/refs/heads/main') {
    const c = repo.commits.get(body.sha)!;
    if (!body.force && c.parent !== repo.head) return json({ message: 'Update is not a fast forward' }, 422);
    repo.head = body.sha;
    repo.commitCount++;
    return json({ object: { sha: body.sha } });
  }
  if (method === 'PUT' && path.startsWith('/contents/')) {
    // 빈 저장소 초기화용
    const filePath = decodeURIComponent(path.slice('/contents/'.length));
    const bytes = new Uint8Array(Buffer.from(body.content, 'base64'));
    const sha = gitBlobSha(bytes);
    repo.blobs.set(sha, bytes);
    const t = new Map(headTree());
    t.set(filePath, sha);
    const treeSha = `tree${++treeCounter}`;
    repo.trees.set(treeSha, t);
    const cSha = `commit${++commitCounter}`;
    repo.commits.set(cSha, { tree: treeSha, parent: repo.head || undefined, message: body.message });
    repo.head = cSha;
    repo.commitCount++;
    return json({ content: { sha } }, 201);
  }
  if (method === 'GET' && path.startsWith('/contents/')) {
    const filePath = path.slice('/contents/'.length).split('/').map(decodeURIComponent).join('/');
    const sha = headTree().get(filePath);
    if (!sha) return json({ message: 'Not Found' }, 404);
    return new Response(repo.blobs.get(sha)!, { status: 200 });
  }
  return json({ message: `unhandled ${method} ${path}` }, 500);
}

const config: GitHubConfig = {
  owner: 'me',
  repo: 'memo',
  token: 't',
  branch: 'main',
  notesDir: 'notes',
  isConnected: true,
};

function fileText(p: string): string {
  const sha = headTree().get(p);
  return sha ? new TextDecoder().decode(repo.blobs.get(sha)!) : '';
}

function bigPdfDataUrl(sizeBytes: number, seed = 7): string {
  const bytes = Buffer.alloc(sizeBytes);
  for (let i = 0; i < sizeBytes; i++) bytes[i] = (i * seed + 13) % 251;
  return `data:application/pdf;base64,${bytes.toString('base64')}`;
}

function makeNote(id: string, content: string, attachments?: Record<string, AttachmentItem>): Note {
  const now = new Date().toISOString();
  return {
    id,
    projectId: 'proj-1',
    title: `메모 ${id}`,
    content,
    attachments,
    isLocalOnly: false,
    syncStatus: 'pending',
    createdAt: now,
    updatedAt: now,
  };
}

function resetLocal() {
  mem.notes.clear();
  mem.projects.clear();
  mem.blobs.clear();
  mem.tombstones = [];
  const proj: Project = { id: 'proj-1', name: '업무', parentId: null, isLocalOnly: false, createdAt: '2026-01-01T00:00:00Z' } as Project;
  mem.projects.set(proj.id, proj);
}

beforeEach(() => {
  repo = newRepo();
  resetLocal();
  mem.config = config;
  vi.stubGlobal('fetch', vi.fn(fakeFetch));
});

afterEach(() => {
  vi.unstubAllGlobals();
});

describe('GitHub 동기화 v2: 첨부 분리 + 커밋 1개', () => {
  it('첨부는 attachments/에 원본 그대로 1번만, .md에는 참조만 저장된다', async () => {
    const pdf = bigPdfDataUrl(200_000);
    mem.notes.set('note-aaaaaa', makeNote('note-aaaaaa', '첫 내용', {
      'att-1': { id: 'att-1', name: '보고서.pdf', type: 'application/pdf', data: pdf, size: 200_000 },
    }));

    const s1 = await syncWithGitHub(config);
    expect(s1.uploaded).toBe(1);

    const paths = Array.from(headTree().keys());
    const attPath = paths.find((p) => p.startsWith('attachments/'))!;
    expect(attPath).toMatch(/^attachments\/[0-9a-f]{2}\/[0-9a-f]{64}\.pdf$/);
    // 원본 바이트 그대로 저장 (Base64 팽창 없음)
    expect(repo.blobs.get(headTree().get(attPath)!)!.length).toBe(200_000);

    const mdPath = paths.find((p) => p.endsWith('.md'))!;
    const md = fileText(mdPath);
    expect(md).toContain('format: "2"');
    expect(md).not.toContain('base64,');
    expect(md.length).toBeLessThan(2000);

    const local = mem.notes.get('note-aaaaaa');
    expect(local.syncStatus).toBe('synced');
    expect(local.githubFormat).toBe(2);
    expect(local.attachments['att-1'].data).toBe(pdf); // 로컬 데이터는 그대로
  });

  it('글자만 고치면 .md만 올라가고 첨부는 다시 올라가지 않는다 (동기화 1회 = 커밋 1개)', async () => {
    const pdf = bigPdfDataUrl(300_000);
    mem.notes.set('note-bbbbbb', makeNote('note-bbbbbb', 'v1', {
      'att-1': { id: 'att-1', name: 'a.pdf', type: 'application/pdf', data: pdf, size: 300_000 },
    }));
    await syncWithGitHub(config);
    const commitsAfterFirst = repo.commitCount;
    const bytesAfterFirst = repo.postedBlobBytes;

    for (let i = 2; i <= 10; i++) {
      const n = mem.notes.get('note-bbbbbb');
      mem.notes.set('note-bbbbbb', { ...n, content: `v${i}`, syncStatus: 'pending', updatedAt: new Date(Date.now() + i * 1000).toISOString() });
      const s = await syncWithGitHub(config);
      expect(s.commits).toBe(1);
      expect(s.uploadedBytes!).toBeLessThan(5000);
    }
    expect(repo.commitCount - commitsAfterFirst).toBe(9);
    // 9번 수정 동안 보낸 양은 .md 몇 KB뿐
    expect(repo.postedBlobBytes - bytesAfterFirst).toBeLessThan(9 * 5000);
    expect(Array.from(headTree().keys()).filter((p) => p.startsWith('attachments/')).length).toBe(1);
  });

  it('변경이 없으면 커밋을 만들지 않는다', async () => {
    mem.notes.set('note-cccccc', makeNote('note-cccccc', '내용'));
    await syncWithGitHub(config);
    const before = repo.commitCount;
    const s = await syncWithGitHub(config);
    expect(s.commits).toBe(0);
    expect(repo.commitCount).toBe(before);
  });

  it('여러 메모를 고쳐도 커밋은 1개, 같은 파일은 한 번만 저장된다', async () => {
    const pdf = bigPdfDataUrl(50_000);
    for (const id of ['note-d00001', 'note-d00002', 'note-d00003']) {
      mem.notes.set(id, makeNote(id, id, { 'att-x': { id: 'att-x', name: 'same.pdf', type: 'application/pdf', data: pdf, size: 50_000 } }));
    }
    await syncWithGitHub(config); // 빈 저장소 초기화 커밋 + 동기화 커밋
    const attFiles = Array.from(headTree().keys()).filter((p) => p.startsWith('attachments/'));
    expect(attFiles.length).toBe(1);
    expect(Array.from(headTree().keys()).filter((p) => p.endsWith('.md')).length).toBe(3);
    const lastCommit = repo.commits.get(repo.head!)!;
    expect(lastCommit.message).toContain('메모 3개');
  });

  it('첨부를 편집하면 새 파일이 올라가고 안 쓰는 예전 파일은 정리된다', async () => {
    mem.notes.set('note-eeeeee', makeNote('note-eeeeee', 'x', {
      'att-1': { id: 'att-1', name: 'a.pdf', type: 'application/pdf', data: bigPdfDataUrl(10_000, 3), size: 10_000 },
    }));
    await syncWithGitHub(config);
    const oldAtt = Array.from(headTree().keys()).find((p) => p.startsWith('attachments/'))!;

    const n = mem.notes.get('note-eeeeee');
    n.attachments['att-1'] = { ...n.attachments['att-1'], data: bigPdfDataUrl(10_000, 5) };
    mem.notes.set('note-eeeeee', { ...n, syncStatus: 'pending', updatedAt: new Date(Date.now() + 5000).toISOString() });
    await syncWithGitHub(config);

    // 예전 파일은 바로 지우지 않고 7일 정리 대기 (아직 동기화 안 한 기기가 예전 버전을 열 수 있게)
    const attFiles = () => Array.from(headTree().keys()).filter((p) => /^attachments\/[0-9a-f]{2}\//.test(p));
    expect(attFiles().length).toBe(2);
    expect(attFiles()).toContain(oldAtt);
    expect(fileText('attachments/.orphans.json')).toContain(oldAtt);

    // 다음 동기화(6일 뒤)에도 유지
    const realNow = Date.now;
    const spy = vi.spyOn(Date, 'now');
    spy.mockReturnValue(realNow() + 6 * 24 * 3600 * 1000);
    await syncWithGitHub(config);
    expect(attFiles()).toContain(oldAtt);

    // 8일 뒤 동기화에서 정리
    spy.mockReturnValue(realNow() + 8 * 24 * 3600 * 1000);
    await syncWithGitHub(config);
    spy.mockRestore();
    expect(attFiles().length).toBe(1);
    expect(attFiles()[0]).not.toBe(oldAtt);
    expect(headTree().has('attachments/.orphans.json')).toBe(false);
  });

  it('다른 기기가 아직 예전 버전 메모를 가지고 있어도, 첨부를 열 때 404가 나지 않는다', async () => {
    mem.notes.set('note-rrrrrr', makeNote('note-rrrrrr', 'x', {
      'att-1': { id: 'att-1', name: 'big.xlsx', type: 'application/octet-stream', data: bigPdfDataUrl(11 * 1024 * 1024, 3), size: 11 * 1024 * 1024 },
    }));
    await syncWithGitHub(config);
    // 기기 B가 받음 (큰 파일이라 열 때 받기 상태)
    const deviceA = new Map(Array.from(mem.notes.entries()).map(([k, v]) => [k, structuredClone(v)]));
    resetLocal();
    await syncWithGitHub(config);
    const deviceB = structuredClone(mem.notes.get('note-rrrrrr'));
    expect(deviceB.attachments['att-1'].data).toMatch(/^idb-blob:sha256:/);

    // 기기 A가 첨부를 고쳐 올리고, 한 번 더 동기화(정리 단계 실행)
    mem.notes.clear();
    mem.blobs.clear();
    for (const [k, v] of deviceA) mem.notes.set(k, v);
    const n = mem.notes.get('note-rrrrrr');
    n.attachments['att-1'] = { ...n.attachments['att-1'], data: bigPdfDataUrl(11 * 1024 * 1024, 5) };
    mem.notes.set('note-rrrrrr', { ...n, syncStatus: 'pending', updatedAt: new Date(Date.now() + 5000).toISOString() });
    await syncWithGitHub(config);
    await syncWithGitHub(config);

    // 기기 B: 동기화 전에 예전 버전 첨부를 열어도 받아짐
    mem.notes.clear();
    mem.blobs.clear();
    mem.notes.set('note-rrrrrr', deviceB);
    const bytes = await resolveBytesFromDataOrUrl(deviceB.attachments['att-1'].data);
    expect(bytes.length).toBe(11 * 1024 * 1024);
  });

  it('다른 기기: 작은 첨부는 바로 받고, 큰 첨부는 열 때 받는다', async () => {
    const small = bigPdfDataUrl(20_000);
    const large = bigPdfDataUrl(11 * 1024 * 1024, 11);
    mem.notes.set('note-ffffff', makeNote('note-ffffff', '본문', {
      's': { id: 's', name: 'small.pdf', type: 'application/pdf', data: small, size: 20_000 },
      'l': { id: 'l', name: 'large.pdf', type: 'application/pdf', data: large, size: 11 * 1024 * 1024 },
    }));
    await syncWithGitHub(config);

    // 두 번째 기기 시뮬레이션: 로컬 비움
    resetLocal();
    const s = await syncWithGitHub(config);
    expect(s.downloaded).toBe(1);
    const got = mem.notes.get('note-ffffff');
    expect(got.content).toBe('본문');
    expect(got.attachments.s.data).toBe(small);
    expect(got.attachments.l.data).toMatch(/^idb-blob:sha256:[0-9a-f]{64}\.pdf$/);
    expect(mem.blobs.size).toBe(0); // 아직 안 받음

    // 열 때(바이트 요청 시) GitHub에서 받아 로컬에 저장
    const bytes = await resolveBytesFromDataOrUrl(got.attachments.l.data);
    expect(bytes.length).toBe(11 * 1024 * 1024);
    expect(mem.blobs.size).toBe(1);

    // 두 번째 기기에서 글자만 고쳐 올려도 첨부는 다시 안 올라감
    const before = repo.postedBlobBytes;
    mem.notes.set('note-ffffff', { ...got, content: '본문2', syncStatus: 'pending', updatedAt: new Date(Date.now() + 9000).toISOString() });
    await syncWithGitHub(config);
    expect(repo.postedBlobBytes - before).toBeLessThan(5000);
    expect(Array.from(headTree().keys()).filter((p) => p.startsWith('attachments/')).length).toBe(2);
  });

  it('예전 방식(첨부 내장) 메모도 읽히고, 다음 업로드 때 새 방식으로 바뀐다', async () => {
    const pdf = bigPdfDataUrl(30_000);
    const legacyNote = makeNote('note-gggggg', '예전 메모', {
      'att-1': { id: 'att-1', name: 'old.pdf', type: 'application/pdf', data: pdf, size: 30_000 },
    });
    const legacyMd = serializeNoteToMarkdown(legacyNote, '업무');
    expect(legacyMd).not.toContain('format:');
    // 원격에 예전 방식 파일을 직접 넣어둠
    await fakeFetch(`${BASE}/contents/notes/%EC%97%85%EB%AC%B4/x_gggggg.md`, {
      method: 'PUT',
      body: JSON.stringify({ message: 'legacy', content: Buffer.from(legacyMd).toString('base64') }),
    });

    await syncWithGitHub(config);
    const got = mem.notes.get('note-gggggg');
    expect(got.attachments['att-1'].data).toBe(pdf);
    expect(got.githubFormat).toBeUndefined();

    mem.notes.set('note-gggggg', { ...got, content: '수정', syncStatus: 'pending', updatedAt: new Date(Date.now() + 9000).toISOString() });
    await syncWithGitHub(config);
    const md = fileText(Array.from(headTree().keys()).find((p) => p.endsWith('.md'))!);
    expect(md).toContain('format: "2"');
    expect(md).not.toContain('base64,');
    expect(mem.notes.get('note-gggggg').githubFormat).toBe(2);
  });

  it('90MB 이상 첨부는 기기 전용으로 두고 메모 글자는 동기화된다', async () => {
    const huge = 'data:application/octet-stream;base64,' + Buffer.alloc(90 * 1024 * 1024 + 10).toString('base64');
    mem.notes.set('note-hhhhhh', makeNote('note-hhhhhh', '큰 파일 메모', {
      'big': { id: 'big', name: 'huge.bin', type: 'application/octet-stream', data: huge, size: 90 * 1024 * 1024 + 10 },
    }));
    const s = await syncWithGitHub(config);
    expect(s.uploaded).toBe(1);
    expect(s.warnings!.some((w) => w.includes('이 기기에만'))).toBe(true);
    expect(Array.from(headTree().keys()).some((p) => p.startsWith('attachments/'))).toBe(false);
    const md = fileText(Array.from(headTree().keys()).find((p) => p.endsWith('.md'))!);
    const parsed = parseMarkdownToNote(md);
    expect(parsed.attachments!.big.deviceOnly).toBe(true);
    expect(parsed.attachments!.big.data).toBe('');
    // 원본 기기의 데이터는 유지
    expect(mem.notes.get('note-hhhhhh').attachments.big.data).toBe(huge);
  });

  it('다른 기기가 먼저 커밋해 브랜치가 앞서 있으면 다시 받아 재시도한다', async () => {
    mem.notes.set('note-iiiiii', makeNote('note-iiiiii', 'a'));
    await syncWithGitHub(config);

    const realFetch = fakeFetch;
    let injected = false;
    vi.stubGlobal('fetch', vi.fn(async (input: any, init?: any) => {
      const method = (init?.method || 'GET').toUpperCase();
      if (!injected && method === 'POST' && String(input).endsWith('/git/commits')) {
        injected = true;
        // 그 사이 다른 기기 커밋 발생
        await realFetch(`${BASE}/contents/notes/other.md`, {
          method: 'PUT',
          body: JSON.stringify({ message: 'other device', content: Buffer.from('---\nid: "note-zzzzzz"\ntitle: "다른"\n---\n\n다른 기기').toString('base64') }),
        });
      }
      return realFetch(input, init);
    }));

    const n = mem.notes.get('note-iiiiii');
    mem.notes.set('note-iiiiii', { ...n, content: 'b', syncStatus: 'pending', updatedAt: new Date(Date.now() + 5000).toISOString() });
    await syncWithGitHub(config);
    expect(mem.notes.get('note-iiiiii').syncStatus).toBe('synced');
    expect(headTree().has('notes/other.md')).toBe(true);
    expect(mem.notes.has('note-zzzzzz')).toBe(true);
  });

  it('기록 비우기: 동기화 후 현재 파일만 담은 부모 없는 커밋으로 교체되고, 다른 기기는 충돌 없이 이어서 동기화한다', async () => {
    const pdf = bigPdfDataUrl(40_000);
    mem.notes.set('note-jjjjjj', makeNote('note-jjjjjj', 'v1', {
      'att-1': { id: 'att-1', name: 'a.pdf', type: 'application/pdf', data: pdf, size: 40_000 },
    }));
    await syncWithGitHub(config);
    // 두 번째 기기 상태 만들기
    const otherDevice = new Map(Array.from(mem.notes.entries()).map(([k, v]) => [k, structuredClone(v)]));

    // 이 기기에서 수정 후(아직 안 올림) 기록 비우기
    const n = mem.notes.get('note-jjjjjj');
    mem.notes.set('note-jjjjjj', { ...n, content: 'v2', syncStatus: 'pending', updatedAt: new Date(Date.now() + 3000).toISOString() });
    const treeBefore = new Map(headTree());
    const { commitSha } = await resetGitHubHistory(config);

    const c = repo.commits.get(repo.head!)!;
    expect(repo.head).toBe(commitSha);
    expect(c.parent).toBeUndefined();
    expect(fileText(Array.from(headTree().keys()).find((p) => p.endsWith('.md'))!)).toContain('v2');
    expect(Array.from(headTree().keys()).filter((p) => p.startsWith('attachments/')).length).toBe(1);
    expect(headTree().size).toBe(treeBefore.size);
    expect(mem.notes.get('note-jjjjjj').syncStatus).toBe('synced');

    // 다른 기기: 예전 기록 기준 상태에서 동기화해도 손실/충돌 없이 최신 내용 수신 (자기 수정도 올라감)
    mem.notes.clear();
    for (const [k, v] of otherDevice) mem.notes.set(k, v);
    mem.notes.set('note-kkkkkk', makeNote('note-kkkkkk', '다른 기기 새 메모'));
    const s2 = await syncWithGitHub(config);
    expect(s2.downloaded).toBe(1);
    expect(s2.uploaded).toBe(1);
    expect(mem.notes.get('note-jjjjjj').content).toBe('v2');
    expect(mem.notes.get('note-jjjjjj').attachments['att-1'].data).toBe(pdf);
    expect(repo.commits.get(repo.head!)!.parent).toBe(commitSha);
  });

  it('한 기기에서 메모를 다른 폴더로 옮기면 다른 기기에서도 같은 폴더로 옮겨진다', async () => {
    const study = { id: 'proj-study', name: '공부', parentId: null, isLocalOnly: false, createdAt: '2026-01-01T00:00:00Z' };
    const gh = { id: 'proj-gh', name: 'GitHub', parentId: 'proj-study', isLocalOnly: false, createdAt: '2026-01-01T00:00:00Z' };
    mem.projects.set(study.id, study);
    mem.projects.set(gh.id, gh);
    mem.notes.set('note-mmmmmm', makeNote('note-mmmmmm', '옮길 메모'));
    await syncWithGitHub(config);

    // 기기 B 상태 저장 (아직 '업무' 폴더)
    const deviceB = new Map(Array.from(mem.notes.entries()).map(([k, v]) => [k, structuredClone(v)]));

    // 기기 A: 공부/GitHub로 이동 (앱의 이동과 같이 제목 접두어 변경 + 대기 상태)
    const n = mem.notes.get('note-mmmmmm');
    mem.notes.set('note-mmmmmm', { ...n, projectId: 'proj-gh', title: '[공부-GitHub] 옮길 메모', syncStatus: 'pending', updatedAt: new Date(Date.now() + 5000).toISOString() });
    await syncWithGitHub(config);
    expect(Array.from(headTree().keys()).some((p) => p.startsWith('notes/공부/GitHub/'))).toBe(true);

    // 기기 B 동기화
    mem.notes.clear();
    for (const [k, v] of deviceB) mem.notes.set(k, v);
    await syncWithGitHub(config);
    const got = mem.notes.get('note-mmmmmm');
    expect(got.projectId).toBe('proj-gh');
    expect(got.title).toBe('[공부-GitHub] 옮길 메모');

    // 이후 양쪽 모두 더 이상 경로를 바꾸는 커밋을 만들지 않음 (핑퐁 없음)
    const before = repo.commitCount;
    await syncWithGitHub(config);
    expect(repo.commitCount).toBe(before);
    expect(Array.from(headTree().keys()).filter((p) => p.endsWith('.md')).length).toBe(1);
  });

  it('예전 버전 때문에 이미 다른 폴더에 있는 메모도 원격 폴더로 맞춰 복구된다 (원격을 되돌리지 않음)', async () => {
    const gh = { id: 'proj-gh2', name: 'GitHub', parentId: null, isLocalOnly: false, createdAt: '2026-01-01T00:00:00Z' };
    mem.projects.set(gh.id, gh);
    mem.notes.set('note-nnnnnn', { ...makeNote('note-nnnnnn', '내용'), projectId: 'proj-gh2', title: '[GitHub] 메모' });
    await syncWithGitHub(config);
    const remotePathBefore = Array.from(headTree().keys()).find((p) => p.endsWith('.md'))!;
    expect(remotePathBefore.startsWith('notes/GitHub/')).toBe(true);

    // 기기 B: 내용/SHA는 같지만 예전 폴더('업무')에 남아 있는 상태
    const n = mem.notes.get('note-nnnnnn');
    mem.notes.set('note-nnnnnn', { ...n, projectId: 'proj-1' });
    const before = repo.commitCount;
    await syncWithGitHub(config);

    expect(mem.notes.get('note-nnnnnn').projectId).toBe('proj-gh2');
    expect(repo.commitCount).toBe(before);
    expect(headTree().has(remotePathBefore)).toBe(true);
  });

  it('이 기기에서 폴더 이름을 바꾸면 원격 파일도 새 경로로 옮겨진다', async () => {
    mem.notes.set('note-oooooo', makeNote('note-oooooo', '내용'));
    await syncWithGitHub(config);
    const p = mem.projects.get('proj-1');
    mem.projects.set('proj-1', { ...p, name: '업무2', updatedAt: new Date(Date.now() + 5000).toISOString() });
    await syncWithGitHub(config);
    const mds = Array.from(headTree().keys()).filter((x) => x.endsWith('.md'));
    expect(mds.length).toBe(1);
    expect(mds[0].startsWith('notes/업무2/')).toBe(true);
    expect(mem.notes.get('note-oooooo').projectId).toBe('proj-1');
  });

  it('사진을 올리는 도중 두 번째 사진을 넣으면, 첫 동기화 후에도 대기 상태로 남고 다음 동기화에서 올라간다', async () => {
    const img1 = bigPdfDataUrl(30_000, 3).replace('application/pdf', 'image/jpeg');
    const img2 = bigPdfDataUrl(30_000, 5).replace('application/pdf', 'image/jpeg');
    mem.notes.set('note-pppppp', makeNote('note-pppppp', '![a](attachment:a1)', {
      a1: { id: 'a1', name: 'a.jpg', type: 'image/jpeg', data: img1, size: 30_000 },
    }));
    await syncWithGitHub(config); // 빈 저장소 초기화 포함

    const n0 = mem.notes.get('note-pppppp');
    mem.notes.set('note-pppppp', { ...n0, content: n0.content + ' ', syncStatus: 'pending', updatedAt: new Date(Date.now() + 1000).toISOString() });

    const realFetch = fakeFetch;
    let injected = false;
    vi.stubGlobal('fetch', vi.fn(async (input: any, init?: any) => {
      if (!injected && (init?.method || 'GET').toUpperCase() === 'POST' && String(input).endsWith('/git/blobs')) {
        injected = true;
        const cur = mem.notes.get('note-pppppp');
        mem.notes.set('note-pppppp', {
          ...cur,
          content: cur.content + '\n![b](attachment:b1)',
          attachments: { ...cur.attachments, b1: { id: 'b1', name: 'b.jpg', type: 'image/jpeg', data: img2, size: 30_000 } },
          syncStatus: 'pending',
          updatedAt: new Date(Date.now() + 2000).toISOString(),
        });
      }
      return realFetch(input, init);
    }));

    await syncWithGitHub(config);
    expect(injected).toBe(true);
    expect(mem.notes.get('note-pppppp').syncStatus).toBe('pending');
    expect(mem.notes.get('note-pppppp').attachments.b1).toBeDefined();

    await syncWithGitHub(config);
    const md = fileText(Array.from(headTree().keys()).find((p) => p.endsWith('.md'))!);
    expect(md).toContain('attachment:b1');
    expect(Array.from(headTree().keys()).filter((p) => p.startsWith('attachments/')).length).toBe(2);
    expect(mem.notes.get('note-pppppp').syncStatus).toBe('synced');

    // 다른 기기에서 두 장 모두 받음
    resetLocal();
    await syncWithGitHub(config);
    const got = mem.notes.get('note-pppppp');
    expect(Object.keys(got.attachments).sort()).toEqual(['a1', 'b1']);
    expect(got.attachments.b1.data).toBe(img2);
  });

  it('원격 변경을 받는 도중 이 기기에서 고친 내용은 덮어쓰지 않는다', async () => {
    mem.notes.set('note-qqqqqq', makeNote('note-qqqqqq', '처음'));
    await syncWithGitHub(config);
    const deviceB = structuredClone(mem.notes.get('note-qqqqqq'));

    // 다른 기기(A)에서 수정해 올림
    const a = mem.notes.get('note-qqqqqq');
    mem.notes.set('note-qqqqqq', { ...a, content: 'A 수정', syncStatus: 'pending', updatedAt: new Date(Date.now() + 1000).toISOString() });
    await syncWithGitHub(config);

    // 기기 B: 받는 도중 사용자가 수정
    mem.notes.set('note-qqqqqq', deviceB);
    const realFetch = fakeFetch;
    let injected = false;
    vi.stubGlobal('fetch', vi.fn(async (input: any, init?: any) => {
      if (!injected && String(input).includes('/git/blobs/')) {
        injected = true;
        const cur = mem.notes.get('note-qqqqqq');
        mem.notes.set('note-qqqqqq', { ...cur, content: 'B에서 새로 쓴 내용', syncStatus: 'pending', updatedAt: new Date(Date.now() + 5000).toISOString() });
      }
      return realFetch(input, init);
    }));
    await syncWithGitHub(config);
    expect(injected).toBe(true);
    expect(mem.notes.get('note-qqqqqq').content).toBe('B에서 새로 쓴 내용');
    expect(mem.notes.get('note-qqqqqq').syncStatus).toBe('pending');
  });

  it('다른 기기에서 고친 버전을 받아 와도 이 기기의 되돌리기용 원본은 남는다', async () => {
    const original = bigPdfDataUrl(8_000, 3);
    const edited = bigPdfDataUrl(8_000, 5);
    mem.notes.set('note-ssssss', makeNote('note-ssssss', '휴가', {
      x: { id: 'x', name: '휴가.xlsx', type: 'application/octet-stream', data: edited, size: 8_000, originalData: original, originalDate: '2026-12-29T00:00:00Z' },
    }));
    await syncWithGitHub(config);
    const deviceA = structuredClone(mem.notes.get('note-ssssss'));
    expect(fileText(Array.from(headTree().keys()).find((p) => p.endsWith('.md'))!)).not.toContain('originalData');

    // 기기 B가 받아서 글자와 첨부를 고쳐 올림
    resetLocal();
    await syncWithGitHub(config);
    const b = mem.notes.get('note-ssssss');
    expect(b.attachments.x.originalData).toBeUndefined();
    b.attachments.x = { ...b.attachments.x, data: bigPdfDataUrl(8_000, 7) };
    mem.notes.set('note-ssssss', { ...b, content: '휴가 B', syncStatus: 'pending', updatedAt: new Date(Date.now() + 5000).toISOString() });
    await syncWithGitHub(config);

    // 기기 A가 받아 옴: 내용은 B 버전, 원본 보관본은 유지
    mem.notes.clear();
    mem.notes.set('note-ssssss', deviceA);
    await syncWithGitHub(config);
    const got = mem.notes.get('note-ssssss');
    expect(got.content).toBe('휴가 B');
    expect(got.attachments.x.data.split(',')[1]).toBe(bigPdfDataUrl(8_000, 7).split(',')[1]);
    expect(got.attachments.x.originalData).toBe(original);
    expect(got.attachments.x.originalDate).toBe('2026-12-29T00:00:00Z');
  });
});
