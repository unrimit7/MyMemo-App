import { compressImageToDataUrl } from './image';
import type { AttachmentItem } from '../types';
import { decodeBytesSmart } from './hexViewer';
import { storeAttachmentFile } from './attachmentStorage';

export interface ProcessedDroppedFile {
  title: string;
  content: string;
  attachments?: Record<string, AttachmentItem>;
  type: 'text' | 'image' | 'pdf' | 'other';
}

export async function fileToDataUrl(file: File): Promise<string> {
  if (typeof FileReader !== 'undefined') {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => resolve(e.target?.result as string);
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }
  const buffer = await file.arrayBuffer();
  const base64 = typeof Buffer !== 'undefined'
    ? Buffer.from(buffer).toString('base64')
    : btoa(String.fromCharCode(...new Uint8Array(buffer)));
  const mime = file.type || 'application/octet-stream';
  return `data:${mime};base64,${base64}`;
}

async function createAttachmentNoteResult(
  file: File,
  opts: {
    title: string;
    headingIcon: string;
    tagPrefix: string;
    safeName: string;
    mimeType: string;
    noteType: ProcessedDroppedFile['type'];
    fallbackLabel: string;
  }
): Promise<ProcessedDroppedFile> {
  try {
    const attId = `att-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    const attItem = await storeAttachmentFile(file, attId, file.name, opts.mimeType);
    return {
      title: opts.title,
      content: `# ${opts.headingIcon} ${opts.safeName}\n\n[${opts.tagPrefix}: ${opts.safeName}](attachment:${attId})\n\n`,
      attachments: {
        [attId]: attItem,
      },
      type: opts.noteType,
    };
  } catch {
    return {
      title: opts.title,
      content: `${opts.fallbackLabel}: ${file.name}`,
      type: opts.noteType,
    };
  }
}

// 드롭된 파일을 분석하여 마크다운 메모용 제목과 본문으로 변환 (거대한 Base64를 본문에서 숨기고 단일 줄 태그로 삽입)
export async function processFileForNote(file: File): Promise<ProcessedDroppedFile> {
  const fileName = file.name;
  const safeName = fileName.replace(/`/g, "'").replace(/[\[\]]/g, '').trim();
  const baseTitle = fileName.replace(/\.[^/.]+$/, '');
  const safeBaseTitle = safeName.replace(/\.[^/.]+$/, '');
  const mimeType = file.type;

  // 1. 마크다운(.md) 파일: 마크다운 메모 본문으로 직접 불러오기 (ANSI/EUC-KR 및 UTF-8 자동 판별 디코딩)
  const lowerName = fileName.toLowerCase();
  if (lowerName.endsWith('.md')) {
    try {
      const buffer = await file.arrayBuffer();
      const bytes = new Uint8Array(buffer);
      const { text } = decodeBytesSmart(bytes);
      return {
        title: baseTitle,
        content: text,
        type: 'text',
      };
    } catch {
      return {
        title: baseTitle,
        content: '(파일을 읽지 못했습니다)',
        type: 'text',
      };
    }
  }

  // 1-2. 텍스트(.txt, .log, .ini, .json) 파일: bin과 동일하게 첨부 카드 및 텍스트/헥스 모달 편집기로 관리
  if (
    lowerName.endsWith('.txt') ||
    lowerName.endsWith('.log') ||
    lowerName.endsWith('.ini') ||
    lowerName.endsWith('.json') ||
    (mimeType.startsWith('text/') && mimeType !== 'text/csv')
  ) {
    return createAttachmentNoteResult(file, {
      title: `[텍스트] ${safeBaseTitle}`,
      headingIcon: '📄',
      tagPrefix: '📄 텍스트',
      safeName,
      mimeType: mimeType || 'text/plain',
      noteType: 'text',
      fallbackLabel: '텍스트 파일',
    });
  }

  // 2. 이미지 파일
  if (mimeType.startsWith('image/')) {
    try {
      const dataUrl = await compressImageToDataUrl(file, 1000, 0.75);
      const attId = `att-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      return {
        title: safeBaseTitle,
        content: `# 🖼️ ${safeBaseTitle}\n\n![${safeName}](attachment:${attId})\n\n`,
        attachments: {
          [attId]: {
            id: attId,
            name: fileName,
            type: mimeType || 'image/webp',
            data: dataUrl,
          },
        },
        type: 'image',
      };
    } catch {
      return {
        title: safeBaseTitle,
        content: `이미지 파일: ${fileName}`,
        type: 'image',
      };
    }
  }

  // 3. PDF 파일
  if (mimeType === 'application/pdf' || lowerName.endsWith('.pdf')) {
    return createAttachmentNoteResult(file, {
      title: `[PDF] ${safeBaseTitle}`,
      headingIcon: '📄',
      tagPrefix: '📄 PDF 문서',
      safeName,
      mimeType: 'application/pdf',
      noteType: 'pdf',
      fallbackLabel: 'PDF 파일',
    });
  }

  // 4. 한글(HWP, HWPX) 파일
  if (lowerName.endsWith('.hwp') || lowerName.endsWith('.hwpx') || mimeType.includes('hwp')) {
    return createAttachmentNoteResult(file, {
      title: `[한글] ${safeBaseTitle}`,
      headingIcon: '📝',
      tagPrefix: '📝 한글 문서',
      safeName,
      mimeType: 'application/x-hwp',
      noteType: 'other',
      fallbackLabel: '한글 파일',
    });
  }

  // 5. 엑셀(XLSX, XLS) 및 CSV 스프레드시트 파일
  if (
    lowerName.endsWith('.xlsx') ||
    lowerName.endsWith('.xls') ||
    lowerName.endsWith('.csv') ||
    mimeType.includes('spreadsheet') ||
    mimeType === 'text/csv'
  ) {
    return createAttachmentNoteResult(file, {
      title: `[엑셀] ${safeBaseTitle}`,
      headingIcon: '📊',
      tagPrefix: '📊 엑셀',
      safeName,
      mimeType: mimeType || (lowerName.endsWith('.csv') ? 'text/csv' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
      noteType: 'other',
      fallbackLabel: '엑셀 파일',
    });
  }

  // 6. 워드(DOCX, DOC) 문서 파일
  if (
    lowerName.endsWith('.docx') ||
    lowerName.endsWith('.doc') ||
    mimeType.includes('wordprocessingml') ||
    mimeType === 'application/msword'
  ) {
    return createAttachmentNoteResult(file, {
      title: `[워드] ${safeBaseTitle}`,
      headingIcon: '📄',
      tagPrefix: '📄 워드',
      safeName,
      mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      noteType: 'other',
      fallbackLabel: '워드 파일',
    });
  }

  // 7. 파워포인트(PPTX, PPT) 프레젠테이션 파일
  if (
    lowerName.endsWith('.pptx') ||
    lowerName.endsWith('.ppt') ||
    mimeType.includes('presentation') ||
    mimeType.includes('powerpoint')
  ) {
    return createAttachmentNoteResult(file, {
      title: `[PPT] ${safeBaseTitle}`,
      headingIcon: '📊',
      tagPrefix: '📊 파워포인트',
      safeName,
      mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      noteType: 'other',
      fallbackLabel: '파워포인트 파일',
    });
  }

  // 8. 바이너리(BIN, DAT, EXE, DLL, HEX, ISO 등) 파일
  if (
    lowerName.endsWith('.bin') ||
    lowerName.endsWith('.dat') ||
    lowerName.endsWith('.exe') ||
    lowerName.endsWith('.dll') ||
    lowerName.endsWith('.so') ||
    lowerName.endsWith('.hex') ||
    lowerName.endsWith('.iso') ||
    lowerName.endsWith('.rom') ||
    lowerName.endsWith('.o') ||
    lowerName.endsWith('.obj')
  ) {
    return createAttachmentNoteResult(file, {
      title: `[바이너리] ${safeBaseTitle}`,
      headingIcon: '💾',
      tagPrefix: '💾 바이너리',
      safeName,
      mimeType: mimeType || 'application/octet-stream',
      noteType: 'other',
      fallbackLabel: '바이너리 파일',
    });
  }

  // 9. 기타 일반 파일 (링크 형태)
  return createAttachmentNoteResult(file, {
    title: safeBaseTitle,
    headingIcon: '📎',
    tagPrefix: '📎 파일',
    safeName,
    mimeType: mimeType || 'application/octet-stream',
    noteType: 'other',
    fallbackLabel: '파일',
  });
}
