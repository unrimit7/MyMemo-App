import React, { useState, useEffect, useMemo, useRef } from 'react';
import { useCtrlWheelZoom } from '../hooks/useCtrlWheelZoom';
import { coverTableWithCanvas, ignoresLightOptOut } from '../utils/tableCanvasPaint';
import { attachPinchZoom, TOUCH_ZOOM_MAX, TOUCH_ZOOM_MIN } from '../utils/touchZoom';
import { 
  X, 
  Search, 
  Download, 
  Printer,
  Edit3, 
  FileSpreadsheet, 
  Copy, 
  Check, 
  ZoomIn, 
  ZoomOut 
} from 'lucide-react';
import { parseExcelWorkbook, parseExcelWorkbookWithStyles, sheetRowsToMarkdownTable, buildMergeMap, getColumnLabel, borderCss, cellLook, placeImages, type ParsedWorkbook } from '../utils/excelViewer';
import type { SheetImage } from '../utils/excelMetrics';
import { printExcelAttachment, printErrorMessage, isPrintDialogOpen } from '../utils/printAttachment';
import { useFloatingWindow } from './useFloatingWindow';
import { PageThumbnailSidebar, SheetGridThumb } from './PageThumbnailSidebar';

/** 큰 화면 뷰어가 한 번에 그리는 행 수 (큰 파일에서 멈춤 방지) */
const VIEW_ROW_STEP = 1000;

interface ExcelViewerModalProps {
  isOpen: boolean;
  onClose: () => void;
  data: string;
  title: string;
  attId?: string;
  onOpenEditor?: () => void;
  onImportTable?: (markdownTable: string) => void;
}

export const ExcelViewerModal: React.FC<ExcelViewerModalProps> = ({
  isOpen,
  onClose,
  data,
  title,
  attId,
  onOpenEditor,
  onImportTable,
}) => {
  const [workbook, setWorkbook] = useState<ParsedWorkbook | null>(null);
  const [activeSheetName, setActiveSheetName] = useState<string>('');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [zoom, setZoom] = useState<number>(1.0);
  const [copied, setCopied] = useState<boolean>(false);
  // 큰 시트에서 한 번에 수만 행을 그리면 화면이 멈춘다. 처음에는 일부만 그리고 '더 보기'로 늘린다.
  const [rowLimit, setRowLimit] = useState<number>(VIEW_ROW_STEP);

  const containerRef = useRef<HTMLDivElement>(null);
  const contentRef = useRef<HTMLDivElement>(null);
  const floating = useFloatingWindow({ id: 'excel-viewer', defaultWidth: 1400, defaultHeight: 900, wideModal: true, edgeToEdgeOnPhone: true });
  const { toggleFullscreen } = floating;

  // 워크북 로드 (동기 즉시 표시 + 비동기 원본 서식/스타일 보강)
  useEffect(() => {
    if (!isOpen || !data) return;
    let isCancelled = false;
    try {
      // 1. 빠른 초기 파싱으로 즉시 표시
      const quickParsed = parseExcelWorkbook(data, attId);
      setWorkbook(quickParsed);
      setActiveSheetName(quickParsed.sheetNames[0] || 'Sheet1');
      setSearchQuery('');
      setZoom(1.0);

      // 2. 비동기 ExcelJS 스타일 파싱으로 글자색/채우기색/테두리 완벽 반영
      parseExcelWorkbookWithStyles(data, attId).then((styledParsed) => {
        if (!isCancelled && styledParsed.cellStyles) {
          setWorkbook(styledParsed);
        }
      });
    } catch (err) {
      console.error('엑셀 뷰어 로드 실패:', err);
    }
    return () => {
      isCancelled = true;
    };
  }, [isOpen, data, attId]);

  // 현재 활성화된 시트 데이터
  const activeRows = useMemo(() => {
    if (!workbook || !activeSheetName) return [];
    return workbook.sheets[activeSheetName] || [];
  }, [workbook, activeSheetName]);

  // 현재 활성화된 시트의 병합 목록
  const activeMerges = useMemo(() => {
    if (!workbook || !activeSheetName || !workbook.merges) return [];
    return workbook.merges[activeSheetName] || [];
  }, [workbook, activeSheetName]);

  // 숨긴 행·열 (엑셀처럼 큰 화면에서도 보이지 않게, 검색에서도 제외)
  const hiddenRowSet = useMemo(() => new Set(workbook?.hiddenRows?.[activeSheetName] || []), [workbook, activeSheetName]);
  const hiddenColSet = useMemo(() => new Set(workbook?.hiddenCols?.[activeSheetName] || []), [workbook, activeSheetName]);
  const sheetColWidths = workbook?.colWidths?.[activeSheetName] || [];
  const sheetRowHeights = workbook?.rowHeights?.[activeSheetName] || [];
  const layout = workbook?.layouts?.[activeSheetName];
  const visibleSpan = (start: number, span: number, hidden: Set<number>) => {
    let n = 0;
    for (let i = start; i < start + span; i++) if (!hidden.has(i)) n++;
    return n;
  };

  // 병합 셀 맵
  const mergeMap = useMemo(() => {
    return buildMergeMap(activeMerges);
  }, [activeMerges]);

  const imagesAt = useMemo(
    () => (workbook ? placeImages(workbook, activeSheetName, mergeMap) : new Map()),
    [workbook, activeSheetName, mergeMap]
  );

  // 최대 열 수 계산
  const colCount = useMemo(() => {
    let max = 0;
    activeRows.forEach((r) => {
      max = Math.max(max, r.length);
    });
    activeMerges.forEach((m) => {
      max = Math.max(max, m.e.c + 1);
    });
    return Math.max(max, 1);
  }, [activeRows, activeMerges]);

  // 검색 필터링된 행 목록 및 매칭 셀 좌표 계산
  // 시트·검색어가 바뀌면 다시 처음 분량만
  useEffect(() => {
    setRowLimit(VIEW_ROW_STEP);
  }, [activeSheetName, searchQuery, data]);

  const { filteredRows, matchCount } = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) {
      return {
        filteredRows: activeRows.map((row, idx) => ({ row, originalIndex: idx })).filter(({ originalIndex }) => !hiddenRowSet.has(originalIndex)),
        matchCount: 0,
      };
    }

    let count = 0;
    const filtered: { row: (string | number)[]; originalIndex: number }[] = [];

    activeRows.forEach((row, originalIndex) => {
      if (hiddenRowSet.has(originalIndex)) return;
      let rowMatches = false;
      row.forEach((cell, cIdx) => {
        if (hiddenColSet.has(cIdx)) return;
        if (cell !== undefined && cell !== null && String(cell).toLowerCase().includes(q)) {
          rowMatches = true;
          count++;
        }
      });
      if (rowMatches) {
        filtered.push({ row, originalIndex });
      }
    });

    return { filteredRows: filtered, matchCount: count };
  }, [activeRows, searchQuery, hiddenRowSet, hiddenColSet]);

  // 마크다운 표 복사 핸들러
  const handleCopyMarkdown = () => {
    if (activeRows.length === 0) return;
    const md = sheetRowsToMarkdownTable(activeRows);
    navigator.clipboard.writeText(md).then(() => {
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    });
  };

  // 마크다운 표 메모 본문으로 삽입 핸들러
  const handleImport = () => {
    if (activeRows.length === 0) return;
    const md = sheetRowsToMarkdownTable(activeRows);
    if (onImportTable) {
      onImportTable(md);
      onClose();
    }
  };

  // 메모는 빼고 이 문서만 인쇄
  const [isPrinting, setIsPrinting] = useState<boolean>(false);
  const handlePrintRef = useRef<((host?: Document) => void) | null>(null);
  const handlePrint = async (host?: Document) => {
    if (isPrinting) return;
    setIsPrinting(true);
    try {
      await printExcelAttachment(data, title, activeSheetName, host);
    } catch (err) {
      console.error('첨부 인쇄 실패:', err);
      alert(printErrorMessage(err));
    } finally {
      setIsPrinting(false);
    }
  };
  handlePrintRef.current = handlePrint;

  // 다운로드 핸들러
  const handleDownload = () => {
    const link = document.createElement('a');
    link.href = data;
    link.download = title.endsWith('.xlsx') || title.endsWith('.csv') || title.endsWith('.xls')
      ? title
      : `${title}.xlsx`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  // Esc 키 모달 닫기
  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (isPrintDialogOpen()) return;
        e.preventDefault();
        e.stopPropagation();
        onClose();
      } else if ((e.ctrlKey || e.metaKey) && e.code === 'KeyP') {
        // Ctrl+P: 웹 화면 대신 이 문서만 인쇄
        e.preventDefault();
        e.stopPropagation();
        handlePrintRef.current?.();
      } else if (e.altKey && e.key === 'Enter') {
        // Alt+Enter: 화면 전체로 크게 보기 켜기/끄기
        e.preventDefault();
        e.stopPropagation();
        toggleFullscreen();
      }
    };
    window.addEventListener('keydown', handleKeyDown, true);
    return () => window.removeEventListener('keydown', handleKeyDown, true);
  }, [isOpen, onClose, toggleFullscreen]);

  // 보기 영역 위 Ctrl+휠은 브라우저 대신 문서 배율만 바꾼다 (버튼과 같은 범위)
  useCtrlWheelZoom(containerRef, setZoom, { min: TOUCH_ZOOM_MIN, max: TOUCH_ZOOM_MAX, enabled: isOpen });

  // 휴대폰: 두 손가락으로 확대/축소·이동
  useEffect(() => {
    const el = containerRef.current;
    if (!el || !isOpen) return;
    const getContent = () => contentRef.current;
    const detachPinch = attachPinchZoom(el, { getContent, onEnd: setZoom });
    const uncover = ignoresLightOptOut() ? coverTableWithCanvas(el, getContent) : undefined;
    return () => { detachPinch(); uncover?.(); };
  }, [isOpen]);

  if (!isOpen) return null;

  return (
    <div className={floating.modalWrapperClass}>
      {/* 뷰어 메인 팝업 컨테이너 */}
      <div {...floating.windowContainerProps}>
        {/* 상단 툴바 헤더 */}
        <div 
          {...floating.headerProps}
          className="px-4 py-3 bg-slate-900/95 border-b border-slate-800 flex flex-wrap items-center justify-between gap-3 shrink-0"
        >
          <div className="flex items-center gap-2.5 min-w-0">
            <span className="p-1.5 rounded-lg bg-emerald-500/10 text-emerald-400 border border-emerald-500/20">
              <FileSpreadsheet size={18} />
            </span>
            <div className="truncate">
              <h2 className="text-sm md:text-base font-bold text-slate-100 truncate" title={title}>
                {title}
              </h2>
              <div className="flex items-center gap-2 text-[11px] text-slate-400 font-mono">
                <span>시트: {workbook?.sheetNames.length || 1}개</span>
                <span>•</span>
                <span>행: {activeRows.length}개</span>
                <span>•</span>
                <span>열: {colCount}개</span>
              </div>
            </div>
          </div>

          {/* 중앙 검색창 & 줌 컨트롤 */}
          <div className="flex items-center gap-2 flex-1 max-w-md justify-center">
            <div className="relative w-full max-w-xs">
              <Search size={14} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="표 내용 검색..."
                className="w-full pl-8 pr-7 py-1 bg-slate-950 border border-slate-800 rounded-lg text-xs text-slate-200 placeholder-slate-500 focus:outline-none focus:border-indigo-500"
              />
              {searchQuery && (
                <button
                  type="button"
                  onClick={() => setSearchQuery('')}
                  className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-500 hover:text-slate-300"
                >
                  <X size={12} />
                </button>
              )}
            </div>

            {searchQuery && (
              <span className="text-[11px] text-indigo-400 whitespace-nowrap">
                {matchCount}건 발견 ({filteredRows.length}행)
              </span>
            )}

            {/* 확대 / 축소 */}
            <div className="hidden sm:flex items-center gap-1 bg-slate-950 border border-slate-800 rounded-lg p-0.5 text-xs text-slate-300">
              <button
                type="button"
                onClick={() => setZoom((prev) => Math.max(TOUCH_ZOOM_MIN, prev - 0.1))}
                className="p-1 hover:text-white hover:bg-slate-800 rounded"
                title="축소"
              >
                <ZoomOut size={13} />
              </button>
              <span className="px-1 text-[11px] font-mono min-w-[42px] text-center">
                {Math.round(zoom * 100)}%
              </span>
              <button
                type="button"
                onClick={() => setZoom((prev) => Math.min(TOUCH_ZOOM_MAX, prev + 0.1))}
                className="p-1 hover:text-white hover:bg-slate-800 rounded"
                title="확대"
              >
                <ZoomIn size={13} />
              </button>
            </div>
          </div>

          {/* 우측 액션 버튼들 */}
          <div className="flex items-center gap-1.5 shrink-0">
            {onOpenEditor && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenEditor();
                }}
                className="px-2.5 py-1.5 bg-emerald-600/20 hover:bg-emerald-600/30 text-emerald-300 border border-emerald-500/30 rounded-lg text-xs font-semibold flex items-center gap-1.5 transition-colors active:scale-95"
                title="웹에서 스프레드시트 직접 편집 및 행/열 수정"
              >
                <Edit3 size={13} />
                <span>표 직접 편집</span>
              </button>
            )}

            <button
              type="button"
              onClick={handleCopyMarkdown}
              className="px-2.5 py-1.5 bg-slate-800 hover:bg-slate-750 text-slate-200 rounded-lg text-xs font-medium border border-slate-700 flex items-center gap-1.5 transition-colors active:scale-95"
              title="현재 시트를 마크다운 표 형식으로 클립보드에 복사"
            >
              {copied ? <Check size={13} className="text-emerald-400" /> : <Copy size={13} />}
              <span>{copied ? '복사됨!' : '마크다운 복사'}</span>
            </button>

            {onImportTable && (
              <button
                type="button"
                onClick={handleImport}
                className="px-2.5 py-1.5 bg-indigo-600/30 hover:bg-indigo-600 text-indigo-200 hover:text-white rounded-lg text-xs font-semibold border border-indigo-500/40 flex items-center gap-1.5 transition-colors active:scale-95"
                title="현재 시트 표를 메모 본문으로 가져오기"
              >
                <span>📝 메모로 가져오기</span>
              </button>
            )}

            <button
              type="button"
              onClick={(e) => handlePrint(e.currentTarget.ownerDocument)}
              disabled={isPrinting}
              className="px-2.5 py-1.5 bg-slate-800 hover:bg-slate-750 text-slate-200 rounded-lg text-xs font-medium border border-slate-700 flex items-center gap-1.5 transition-colors active:scale-95 disabled:opacity-50"
              title="지금 보이는 시트만 인쇄합니다 (단축키: Ctrl+P)"
            >
              <Printer size={14} />
              <span className="">인쇄</span>
            </button>

            <button
              type="button"
              onClick={handleDownload}
              className="p-1.5 bg-slate-800 hover:bg-slate-700 text-slate-300 hover:text-white rounded-lg border border-slate-700 transition-colors"
              title="파일 다운로드"
            >
              <Download size={15} />
            </button>

            {floating.toggleFullscreenButton}

            {!floating.isFullscreen && floating.toggleFloatingButton}

            <button
              type="button"
              onClick={onClose}
              className="p-1.5 bg-slate-800 hover:bg-rose-900/40 text-slate-400 hover:text-rose-300 rounded-lg border border-slate-700 transition-colors"
              title="닫기 (Esc)"
            >
              <X size={16} />
            </button>
          </div>
        </div>

        {/* 본문: 왼쪽 시트 썸네일 + 오른쪽 표 */}
        <div className="flex-1 flex min-h-0">
        {workbook && workbook.sheetNames.length > 0 && (
          <PageThumbnailSidebar
            storageKey="excel-viewer"
            className="max-sm:hidden"
            unit="시트"
            count={workbook.sheetNames.length}
            current={Math.max(0, workbook.sheetNames.indexOf(activeSheetName))}
            onSelect={(i) => setActiveSheetName(workbook.sheetNames[i])}
            getLabel={(i) => workbook.sheetNames[i]}
            placeholderAspect={4 / 3}
            version={workbook.cellStyles ? 'styled' : 'quick'}
            renderThumb={(i) => {
              const rows = workbook.sheets[workbook.sheetNames[i]] || [];
              const hidden = new Set(workbook.hiddenRows?.[workbook.sheetNames[i]] || []);
              return <SheetGridThumb rows={rows.filter((_, r) => !hidden.has(r)).slice(0, 14)} />;
            }}
            footnote="엑셀은 쪽 대신 시트 단위로 보여줍니다."
          />
        )}
        {/* 메인 스프레드시트 표 영역 (편집기와 일치하는 엑셀 화이트 테마) */}
        <div
          ref={containerRef}
          className="flex-1 min-w-0 overflow-auto bg-[#f8fafc] p-3 select-text"
          style={{ fontSize: `${Math.round(13 * zoom)}px`, colorScheme: 'only light' }}
        >
          {filteredRows.length === 0 ? (
            <div className="h-full flex flex-col items-center justify-center text-slate-400 gap-2">
              <FileSpreadsheet size={36} className="text-slate-400" />
              <p className="text-sm">
                {searchQuery ? '검색된 셀 데이터가 없습니다.' : '시트에 데이터가 없습니다.'}
              </p>
            </div>
          ) : (
            <div ref={contentRef} className="inline-block min-w-full align-middle border border-[#cbd5e1] rounded-lg overflow-hidden bg-white shadow-sm" style={{ zoom }}>
              <table className="min-w-full border-collapse text-left font-sans bg-white">
                {/* 상단 열 헤더 (A, B, C...) */}
                <thead className="bg-[#f1f5f9] sticky top-0 z-20 border-b border-[#cbd5e1] shadow-xs">
                  <tr>
                    <th className="w-12 min-w-[48px] px-2 py-2 text-center text-[11px] font-bold text-[#64748b] bg-[#e2e8f0] border-r border-[#cbd5e1] sticky left-0 z-30 select-none">
                      #
                    </th>
                    {Array.from({ length: colCount }).map((_, cIdx) => hiddenColSet.has(cIdx) ? null : (
                      <th
                        key={cIdx}
                        className={`${layout ? 'px-0' : 'px-3 min-w-[90px]'} py-2 text-[11px] font-mono font-semibold text-[#334155] border-r border-[#cbd5e1] bg-[#f1f5f9] text-center select-none`}
                        style={layout ? { width: sheetColWidths[cIdx] ?? layout.defaultColPx, minWidth: sheetColWidths[cIdx] ?? layout.defaultColPx, maxWidth: sheetColWidths[cIdx] ?? layout.defaultColPx } : undefined}
                      >
                        {getColumnLabel(cIdx)}
                      </th>
                    ))}
                    {/* 원본 열 너비를 지키고 남는 폭은 이 빈 열이 채운다 */}
                    {layout && <th className="excel-filler p-0" />}
                  </tr>
                </thead>

                {/* 행 및 셀 데이터 */}
                <tbody className={layout ? 'font-sans' : 'divide-y divide-[#e2e8f0] font-sans'}>
                  {filteredRows.slice(0, rowLimit).map(({ row, originalIndex }) => (
                    <tr
                      key={originalIndex}
                      className={`hover:bg-[#ecfdf5] transition-colors group ${layout ? '' : 'border-b border-[#e2e8f0]'}`}
                      style={layout ? { height: sheetRowHeights[originalIndex] ?? layout.defaultRowPx } : undefined}
                    >
                      {/* 행 번호 (1, 2, 3...) */}
                      <td className={`px-2 ${layout ? 'py-0' : 'py-1.5'} text-center text-[11px] font-mono font-semibold text-[#64748b] bg-[#f8fafc] border-r border-[#cbd5e1] sticky left-0 z-10 select-none group-hover:text-emerald-700`}>
                        {originalIndex + 1}
                      </td>

                      {/* 열 셀들 */}
                      {Array.from({ length: colCount }).map((_, cIdx) => {
                        const isSearching = searchQuery.trim() !== '';
                        const mergeInfo = !isSearching ? mergeMap.get(`${originalIndex},${cIdx}`) : undefined;

                        // 병합으로 가려진 셀은 렌더링 생략
                        if (mergeInfo?.isCovered || hiddenColSet.has(cIdx)) {
                          return null;
                        }
                        const colSpan = mergeInfo ? visibleSpan(cIdx, mergeInfo.colSpan, hiddenColSet) : 1;
                        const rowSpan = mergeInfo ? visibleSpan(originalIndex, mergeInfo.rowSpan, hiddenRowSet) : 1;

                        const cellVal = row[cIdx];
                        const cellStr = cellVal !== undefined && cellVal !== null ? String(cellVal) : '';
                        const isMatch =
                          isSearching &&
                          cellStr.toLowerCase().includes(searchQuery.trim().toLowerCase());

                        const isMerged = mergeInfo && (mergeInfo.colSpan > 1 || mergeInfo.rowSpan > 1);
                        const cellVisual = workbook?.cellStyles?.[activeSheetName]?.[originalIndex]?.[cIdx];

                        // 테마 독립 스타일: 기본 바탕 흰색, 기본 글자 검정(rgb(0,0,0)), 원본 색상/서식 보존
                        const effectiveBg = isMatch
                          ? '#fef08a'
                          : cellVisual?.bgColor || (isMerged && !layout ? '#f8fafc' : '#ffffff');
                        const effectiveColor = isMatch
                          ? '#78350f'
                          : cellVisual?.isFormulaFallback
                          ? '#94a3b8'
                          : cellVisual?.textColor || '#000000';
                        const isBold = isMatch || (cellVisual?.bold !== undefined ? cellVisual.bold : isMerged);
                        const align = cellVisual?.align || (typeof cellVal === 'number' ? 'right' : 'left');
                        const borderColor = cellVisual?.border?.borderColor || '#e2e8f0';
                        // 원본에 지정된 테두리는 실제 종류·색으로, 나머지는 연한 격자선 (메모 카드와 같은 규칙)
                        const sides = cellVisual?.border?.sides;
                        const grid = '1px solid #e2e8f0';
                        const borderStyle = sides
                          ? {
                              borderTop: sides.top ? borderCss(sides.top.style, sides.top.color) : grid,
                              borderBottom: sides.bottom ? borderCss(sides.bottom.style, sides.bottom.color) : grid,
                              borderLeft: sides.left ? borderCss(sides.left.style, sides.left.color) : grid,
                              borderRight: sides.right ? borderCss(sides.right.style, sides.right.color) : grid,
                            }
                          : { borderRight: `1px solid ${borderColor}`, borderBottom: `1px solid ${borderColor}` };

                        const look = layout
                          ? cellLook(workbook?.cellStyles?.[activeSheetName], layout, originalIndex, cIdx, mergeInfo?.rowSpan, mergeInfo?.colSpan)
                          : undefined;
                        const pics = isSearching ? undefined : imagesAt.get(`${originalIndex},${cIdx}`);

                        return (
                          <td
                            key={cIdx}
                            colSpan={colSpan > 1 ? colSpan : undefined}
                            rowSpan={rowSpan > 1 ? rowSpan : undefined}
                            style={{
                              backgroundColor: effectiveBg,
                              color: effectiveColor,
                              fontWeight: isBold ? 700 : 400,
                              textAlign: align,
                              ...(look ? { ...look, fontStyle: cellVisual?.italic ? 'italic' : 'normal', maxWidth: colSpan > 1 ? 'none' : 0 } : borderStyle),
                              ...(pics ? { position: 'relative' as const } : {}),
                            }}
                            className={look ? 'break-words' : 'px-3 py-1.5 text-xs break-words whitespace-pre-wrap max-w-sm leading-relaxed'}
                          >
                            {cellVisual?.richTextRuns && cellVisual.richTextRuns.length > 0 ? (
                              cellVisual.richTextRuns.map((run, rIdx) => (
                                <span
                                  key={rIdx}
                                  style={{
                                    color: run.color || '#000000',
                                    fontWeight: run.bold ? 700 : 'normal',
                                    fontStyle: run.italic ? 'italic' : 'normal',
                                  }}
                                >
                                  {run.text}
                                </span>
                              ))
                            ) : (
                              <span style={look?.whiteSpace === 'pre' ? { position: 'relative', zIndex: 1 } : undefined}>
                                {cellVisual?.formattedText !== undefined ? cellVisual.formattedText : cellStr}
                              </span>
                            )}
                            {pics?.map(({ image, left, top }: { image: SheetImage; left: number; top: number }) => (
                              <img
                                key={image.id}
                                src={image.dataUrl}
                                alt=""
                                style={{ position: 'absolute', left, top, width: image.width, height: image.height, maxWidth: 'none', zIndex: 5, pointerEvents: 'none' }}
                              />
                            ))}
                          </td>
                        );
                      })}
                      {layout && <td className="excel-filler p-0" />}
                    </tr>
                  ))}
                </tbody>
              </table>
              {filteredRows.length > rowLimit && (
                <div className="flex items-center justify-between gap-2 px-3 py-2 bg-amber-50 border-t border-amber-200 text-xs text-amber-900">
                  <span>
                    화면이 멈추지 않도록 {rowLimit.toLocaleString()}행까지만 표시했습니다. (전체 {filteredRows.length.toLocaleString()}행)
                  </span>
                  <button
                    type="button"
                    onClick={() => setRowLimit((n) => n + VIEW_ROW_STEP)}
                    className="px-2.5 py-1 rounded-md bg-amber-600 hover:bg-amber-500 text-white font-semibold shrink-0"
                  >
                    {VIEW_ROW_STEP.toLocaleString()}행 더 보기
                  </button>
                </div>
              )}
            </div>
          )}
        </div>
        </div>

        {/* 하단 시트 탭 바 */}
        <div className="px-3 py-2 bg-slate-900 border-t border-slate-800 flex items-center justify-between gap-2 shrink-0 select-none">
          <div
            className="flex items-center gap-1.5 overflow-x-auto py-0.5 scrollbar-thin"
            onWheel={(e) => {
              if (!e.shiftKey) {
                e.currentTarget.scrollLeft += e.deltaY;
              }
            }}
          >
            <span className="text-[11px] font-bold text-slate-400 px-1 shrink-0">
              시트 ({workbook?.sheetNames.length || 0}):
            </span>
            {workbook?.sheetNames.map((sheetName) => (
              <button
                key={sheetName}
                type="button"
                onClick={() => setActiveSheetName(sheetName)}
                className={`px-3 py-1 rounded-lg text-xs font-semibold shrink-0 whitespace-nowrap transition-all ${
                  activeSheetName === sheetName
                    ? 'bg-emerald-500/20 text-emerald-300 border border-emerald-500/40 shadow-xs'
                    : 'bg-slate-800 hover:bg-slate-750 text-slate-400 hover:text-slate-200 border border-slate-700/60'
                }`}
              >
                {sheetName}
              </button>
            ))}
          </div>

          <div className="text-[11px] text-slate-500 hidden sm:block shrink-0">
            마우스 휠이나 터치로 상하좌우 부드럽게 스크롤할 수 있습니다.
          </div>
        </div>

        {floating.resizeHandle}
      </div>
    </div>
  );
};
