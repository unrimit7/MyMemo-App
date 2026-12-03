import { describe, it, expect } from 'vitest';
import {
  decodeBase64Prefix,
  decodeTextPreviewPrefix,
  formatAttachmentSize,
  bytesToBase64,
  IDB_BLOB_PREFIX,
} from '../src/utils/attachmentStorage';
import { createAttachmentCardHtml } from '../src/utils/attachment';
import { exportBackupDataAsync } from '../src/utils/backup';
import type { AttachmentItem, Note, Project } from '../src/types';

describe('대용량 로컬 첨부파일(idb-blob) 및 부분 미리보기 디코딩 테스트', () => {
  it('1. decodeBase64Prefix는 전체 Data URL을 디코딩하지 않고 앞부분 maxBytes만 정확히 디코딩해야 한다', () => {
    const raw = new Uint8Array(100);
    for (let i = 0; i < 100; i++) raw[i] = i;
    const dataUrl = `data:application/octet-stream;base64,${bytesToBase64(raw)}`;

    const { bytes, isTruncated } = decodeBase64Prefix(dataUrl, 64);
    expect(isTruncated).toBe(true);
    expect(bytes.length).toBe(64);
    expect(Array.from(bytes)).toEqual(Array.from(raw.slice(0, 64)));
  });

  it('2. decodeTextPreviewPrefix는 12KB 절단 경계에서 UTF-8 한글 문자가 중간에 잘려도 EUC-KR로 오판하지 않아야 한다', () => {
    const fullBytes = new TextEncoder().encode('안녕하세요 반갑습니다 테스트 문장입니다.');
    // 마지막 한글 3바이트 글자의 1바이트만 남기고 자른 상태 시뮬레이션 (마지막 '다' 또는 '.' 제거)
    // '안녕하세요' = 15바이트. 16바이트(' ' 포함) 다음 '반'(3바이트)의 앞 2바이트에서 절단 -> index 18
    const cutBytes = fullBytes.slice(0, 18);

    const result = decodeTextPreviewPrefix(cutBytes, true);
    expect(result.encoding).toBe('utf-8');
    expect(result.text).toContain('안녕하세요');
  });

  it('3. idb-blob: 참조를 가진 대용량 .bin 및 .txt 첨부파일이 previewHeadBase64와 용량 배지로 즉시 카드 렌더링되어야 한다', () => {
    const sampleText = '대용량 로컬 전용 로그 파일 첫 줄\n둘째 줄 데이터\n셋째 줄 끝';
    const sampleBytes = new TextEncoder().encode(sampleText);
    const previewHeadBase64 = bytesToBase64(sampleBytes);

    const bigTxtAtt: AttachmentItem = {
      id: 'att-big-txt',
      name: 'huge_log_80mb.txt',
      type: 'text/plain',
      data: `${IDB_BLOB_PREFIX}att-big-txt`,
      size: 80 * 1024 * 1024,
      previewHeadBase64,
    };

    const txtHtml = createAttachmentCardHtml(bigTxtAtt, '[📄 텍스트: huge_log_80mb.txt]');
    expect(txtHtml).toContain('text-inline-viewer');
    expect(txtHtml).toContain('80.0 MB');
    expect(txtHtml).toContain('TEXT / UTF-8');
    expect(txtHtml).toContain('대용량 로컬 전용 로그 파일 첫 줄');

    const bigBinAtt: AttachmentItem = {
      id: 'att-big-bin',
      name: 'firmware_120mb.bin',
      type: 'application/octet-stream',
      data: `${IDB_BLOB_PREFIX}att-big-bin`,
      size: 120 * 1024 * 1024,
      previewHeadBase64,
    };

    const binHtml = createAttachmentCardHtml(bigBinAtt, '[💾 바이너리: firmware_120mb.bin]');
    expect(binHtml).toContain('binary-inline-viewer');
    expect(binHtml).toContain('120.0 MB');
    expect(binHtml).toContain('HEX / BINARY');
  });

  it('4. idb-blob: 참조를 가진 대용량 엑셀/PDF 파일도 동기 카드 생성 시 오류 없이 플레이스홀더와 용량 배지를 렌더링해야 한다', () => {
    const bigXlsx: AttachmentItem = {
      id: 'att-big-xlsx',
      name: 'data_75mb.xlsx',
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      data: `${IDB_BLOB_PREFIX}att-big-xlsx`,
      size: 75 * 1024 * 1024,
    };

    const html = createAttachmentCardHtml(bigXlsx, '[📊 엑셀: data_75mb.xlsx]');
    expect(html).toContain('excel-inline-viewer');
    expect(html).toContain('75.0 MB');
    expect(html).toContain('대용량 스프레드시트를 불러오는 중입니다');
  });

  it('5. formatAttachmentSize는 바이트/KB/MB/GB 단위를 정확히 포맷해야 한다', () => {
    expect(formatAttachmentSize(512)).toBe('512 B');
    expect(formatAttachmentSize(2048)).toBe('2 KB');
    expect(formatAttachmentSize(75 * 1024 * 1024)).toBe('75.0 MB');
    expect(formatAttachmentSize(1.5 * 1024 * 1024 * 1024)).toBe('1.50 GB');
  });

  it('6. exportBackupDataAsync는 청크 직렬화를 통해 올바른 MyMemo JSON 백업을 생성해야 한다', async () => {
    const projects: Project[] = [
      { id: 'p1', name: '보안 메모', isLocalOnly: true, createdAt: '2026-01-01T00:00:00Z' },
    ];
    const notes: Note[] = [
      {
        id: 'n1',
        projectId: 'p1',
        title: '테스트1',
        content: '본문1',
        isLocalOnly: true,
        syncStatus: 'local_only',
        createdAt: '2026-01-01T00:00:00Z',
        updatedAt: '2026-01-01T00:00:00Z',
      },
      {
        id: 'n2',
        projectId: 'p1',
        title: '테스트2',
        content: '본문2',
        isLocalOnly: true,
        syncStatus: 'local_only',
        createdAt: '2026-01-02T00:00:00Z',
        updatedAt: '2026-01-02T00:00:00Z',
      },
    ];

    const res = await exportBackupDataAsync(projects, notes, true);
    const jsonText = await res.blob.text();
    const parsed = JSON.parse(jsonText);

    expect(parsed.appName).toBe('MyMemo');
    expect(parsed.projects).toHaveLength(1);
    expect(parsed.notes).toHaveLength(2);
    expect(parsed.notes[1].title).toBe('테스트2');
    expect(res.skippedLargeCount).toBe(0);
  });
});
