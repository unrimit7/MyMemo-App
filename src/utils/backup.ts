import type { AttachmentItem, Note, Project } from '../types';
import { isIdbBlobRef, resolveAttachmentDataUrl } from './attachmentStorage';

export interface MyMemoBackupData {
  version: number;
  appName: 'MyMemo';
  createdAt: string;
  stats: {
    projectsCount: number;
    notesCount: number;
    attachmentsCount: number;
    totalSizeBytes?: number;
  };
  projects: Project[];
  notes: Note[];
}

/**
 * 전체 메모 및 프로젝트를 단일 JSON 백업 파일로 내보내기합니다.
 * @param projects 프로젝트 목록
 * @param notes 메모 목록
 * @param includeAttachments 첨부파일(PDF/이미지 등) 포함 여부 (기본 true)
 */
export function exportBackupData(
  projects: Project[],
  notes: Note[],
  includeAttachments: boolean = true
): { filename: string; blob: Blob; sizeKb: number; attachmentsCount: number } {
  let totalAttachmentsCount = 0;

  // 첨부파일 포함 여부에 따라 데이터 정돈
  const processedNotes: Note[] = notes.map((note) => {
    if (!note.attachments || Object.keys(note.attachments).length === 0) {
      return note;
    }

    totalAttachmentsCount += Object.keys(note.attachments).length;

    if (includeAttachments) {
      return note;
    }

    // 첨부파일 미포함 옵션인 경우 용량 절약을 위해 첨부 데이터 제거
    return {
      ...note,
      attachments: {},
    };
  });

  const now = new Date();
  const dateStr = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}${String(now.getDate()).padStart(2, '0')}_${String(now.getHours()).padStart(2, '0')}${String(now.getMinutes()).padStart(2, '0')}`;
  const suffix = includeAttachments ? 'full' : 'text_only';
  const filename = `mymemo_backup_${dateStr}_${suffix}.json`;

  const backupData: MyMemoBackupData = {
    version: 2,
    appName: 'MyMemo',
    createdAt: now.toISOString(),
    stats: {
      projectsCount: projects.length,
      notesCount: processedNotes.length,
      attachmentsCount: includeAttachments ? totalAttachmentsCount : 0,
    },
    projects,
    notes: processedNotes,
  };

  const jsonString = JSON.stringify(backupData, null, 2);
  const blob = new Blob([jsonString], { type: 'application/json;charset=utf-8' });
  const sizeKb = Math.round(blob.size / 1024);

  return {
    filename,
    blob,
    sizeKb,
    attachmentsCount: backupData.stats.attachmentsCount,
  };
}

/**
 * 대용량 IndexedDB Blob 첨부파일까지 안전하게 포함하여 JSON 백업 Blob을 생성합니다.
 * 단일 문자열 길이 한도(512MB)를 피하기 위해 메모 단위로 JSON 청크를 나누어 Blob으로 결합합니다.
 */
export async function exportBackupDataAsync(
  projects: Project[],
  notes: Note[],
  includeAttachments: boolean = true
): Promise<{
  filename: string;
  blob: Blob;
  sizeKb: number;
  attachmentsCount: number;
  skippedLargeCount: number;
}> {
  let totalAttachmentsCount = 0;
  let skippedLargeCount = 0;
  const noteJsonChunks: string[] = [];

  for (let i = 0; i < notes.length; i++) {
    const note = notes[i];
    let processedNote: Note = note;

    if (note.attachments && Object.keys(note.attachments).length > 0) {
      totalAttachmentsCount += Object.keys(note.attachments).length;
      if (!includeAttachments) {
        processedNote = { ...note, attachments: {} };
      } else {
        const resolvedAtts: Record<string, AttachmentItem> = {};
        for (const [id, att] of Object.entries(note.attachments)) {
          if (isIdbBlobRef(att?.data)) {
            // 단일 파일 350MB 초과는 Base64 문자열 생성 시 512MB JS 문자열 한도에 걸릴 수 있어 건너뜀
            if ((att.size || 0) > 350 * 1024 * 1024) {
              resolvedAtts[id] = att;
              skippedLargeCount++;
            } else {
              try {
                const dataUrl = await resolveAttachmentDataUrl(att);
                const { previewHeadBase64, ...rest } = att;
                void previewHeadBase64;
                resolvedAtts[id] = { ...rest, data: dataUrl };
              } catch {
                resolvedAtts[id] = att;
                skippedLargeCount++;
              }
            }
          } else {
            resolvedAtts[id] = att;
          }
        }
        processedNote = { ...note, attachments: resolvedAtts };
      }
    }

    noteJsonChunks.push((i === 0 ? '' : ',\n    ') + JSON.stringify(processedNote));
  }

  const now = new Date();
  const dateStr = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}${String(now.getDate()).padStart(2, '0')}_${String(now.getHours()).padStart(2, '0')}${String(now.getMinutes()).padStart(2, '0')}`;
  const suffix = includeAttachments ? 'full' : 'text_only';
  const filename = `mymemo_backup_${dateStr}_${suffix}.json`;

  const stats = {
    projectsCount: projects.length,
    notesCount: notes.length,
    attachmentsCount: includeAttachments ? totalAttachmentsCount : 0,
  };

  const headerPart =
    `{\n  "version": 2,\n  "appName": "MyMemo",\n  "createdAt": ${JSON.stringify(now.toISOString())},\n` +
    `  "stats": ${JSON.stringify(stats, null, 2)},\n` +
    `  "projects": ${JSON.stringify(projects, null, 2)},\n` +
    `  "notes": [\n    `;
  const footerPart = `\n  ]\n}\n`;

  const blob = new Blob([headerPart, ...noteJsonChunks, footerPart], {
    type: 'application/json;charset=utf-8',
  });
  const sizeKb = Math.round(blob.size / 1024);

  return {
    filename,
    blob,
    sizeKb,
    attachmentsCount: stats.attachmentsCount,
    skippedLargeCount,
  };
}

/**
 * 브라우저에서 Blob 데이터를 다운로드하도록 트리거합니다.
 */
export function downloadBackupBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

/**
 * 사용자가 선택한 JSON 백업 파일의 유효성을 검사하고 데이터를 파싱합니다.
 */
export async function parseBackupFile(file: File): Promise<MyMemoBackupData> {
  const text = await file.text();
  let parsed: any;
  try {
    parsed = JSON.parse(text);
  } catch {
    throw new Error('유효한 JSON 파일 형식이 아닙니다.');
  }

  if (!parsed || (parsed.appName !== 'MyMemo' && !Array.isArray(parsed.notes))) {
    throw new Error('MyMemo 백업 파일 형식이 아닙니다.');
  }

  const projects: Project[] = Array.isArray(parsed.projects) ? parsed.projects : [];
  const notes: Note[] = Array.isArray(parsed.notes) ? parsed.notes : [];

  let attachmentsCount = 0;
  for (const n of notes) {
    if (n.attachments) {
      attachmentsCount += Object.keys(n.attachments).length;
    }
  }

  return {
    version: parsed.version || 1,
    appName: 'MyMemo',
    createdAt: parsed.createdAt || new Date().toISOString(),
    stats: {
      projectsCount: projects.length,
      notesCount: notes.length,
      attachmentsCount,
    },
    projects,
    notes,
  };
}
