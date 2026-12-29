import React, { useState, useEffect, useRef } from 'react';
import { useCtrlWheelZoom } from '../hooks/useCtrlWheelZoom';
import {
  X,
  Download,
  Printer,
  Edit3,
  FileText,
  Copy,
  Check,
  ZoomIn,
  ZoomOut,
  RotateCcw,
  Loader2
} from 'lucide-react';
import { renderDocxToContainer, extractDocxTextAndHtml } from '../utils/docxViewer';
import { printDocxAttachment, printErrorMessage } from '../utils/printAttachment';
import { useFloatingWindow } from './useFloatingWindow';
import { PageThumbnailSidebar, DomCloneThumb, splitDomPages, type DomPageSlice } from './PageThumbnailSidebar';

interface DocxViewerModalProps {
  isOpen: boolean;
  onClose: () => void;
  data: string;
  title: string;
  attId?: string;
  onOpenEditor?: () => void;
  onImportText?: (text: string) => void;
}

export const DocxViewerModal: React.FC<DocxViewerModalProps> = ({
  isOpen,
  onClose,
  data,
  title,
  onOpenEditor,
  onImportText,
}) => {
  const [zoom, setZoom] = useState<number>(1.0);
  const [isLoading, setIsLoading] = useState<boolean>(true);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [isPrinting, setIsPrinting] = useState<boolean>(false);
  const handlePrintRef = useRef<((host?: Document) => void) | null>(null);
  const [copied, setCopied] = useState<boolean>(false);

  const containerRef = useRef<HTMLDivElement>(null);
  const scrollRef = useRef<HTMLDivElement>(null);
  // 렌더링된 쪽(구역) 요소들: 왼쪽 썸네일 사이드바용
  const [pageEls, setPageEls] = useState<DomPageSlice[]>([]);
  const [currentPageIdx, setCurrentPageIdx] = useState<number>(0);
  const floating = useFloatingWindow({ id: 'docx-viewer', defaultWidth: 880, defaultHeight: 800 });

  // 워드 문서 렌더링
  useEffect(() => {
    if (!isOpen || !data) return;

    let isMounted = true;
    setIsLoading(true);
    setErrorMessage(null);
    setZoom(1.0);
    setPageEls([]);
    setCurrentPageIdx(0);

    const timer = setTimeout(() => {
      if (!containerRef.current) return;

      renderDocxToContainer(data, containerRef.current)
        .then(() => {
          if (!isMounted) return;
          setIsLoading(false);
          const secs = containerRef.current
            ? Array.from(containerRef.current.querySelectorAll<HTMLElement>('section.docx-doc-page, section[class*="docx-doc"]'))
            : [];
          setPageEls(splitDomPages(secs));
        })
        .catch((err) => {
          console.error('워드 문서 렌더링 실패:', err);
          if (isMounted) {
            setErrorMessage('워드(DOCX) 문서를 렌더링하는 중 오류가 발생했습니다.');
            setIsLoading(false);
          }
        });
    }, 50);

    return () => {
      isMounted = false;
      clearTimeout(timer);
    };
  }, [isOpen, data]);

  // 텍스트 복사 핸들러
  const handleCopyText = async () => {
    try {
      const { text } = await extractDocxTextAndHtml(data);
      if (!text.trim()) {
        alert('복사할 텍스트가 없습니다.');
        return;
      }
      await navigator.clipboard.writeText(text);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch (err) {
      console.error('텍스트 복사 실패:', err);
    }
  };

  // 메모 본문으로 가져오기 핸들러
  const handleImport = async () => {
    try {
      const { markdown, text } = await extractDocxTextAndHtml(data);
      const contentToImport = markdown || text;
      if (!contentToImport.trim()) {
        alert('가져올 수 있는 문서 내용이 없습니다.');
        return;
      }
      if (onImportText) {
        onImportText(contentToImport);
        onClose();
      }
    } catch (err) {
      console.error('메모 가져오기 실패:', err);
      alert('워드 문서 내용을 추출하지 못했습니다.');
    }
  };

  // 메모는 빼고 이 문서만 인쇄
  const handlePrint = async (host?: Document) => {
    if (isPrinting || isLoading) return;
    setIsPrinting(true);
    try {
      await printDocxAttachment(data, title, host);
    } catch (err) {
      console.error('워드 인쇄 실패:', err);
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
    link.download = title.endsWith('.docx') || title.endsWith('.doc') ? title : `${title}.docx`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const zoomRef = useRef(zoom);
  zoomRef.current = zoom;

  // 스크롤 위치로 현재 쪽 추적 (썸네일 강조용)
  useEffect(() => {
    const scroller = scrollRef.current;
    if (!scroller || pageEls.length === 0) return;
    let raf = 0;
    const onScroll = () => {
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(() => {
        const top = scroller.getBoundingClientRect().top + scroller.clientHeight * 0.3;
        let idx = 0;
        for (let i = 0; i < pageEls.length; i++) {
          const p = pageEls[i];
          if (p.el.getBoundingClientRect().top + p.top * zoomRef.current <= top) idx = i;
          else break;
        }
        setCurrentPageIdx(idx);
      });
    };
    scroller.addEventListener('scroll', onScroll, { passive: true });
    return () => {
      cancelAnimationFrame(raf);
      scroller.removeEventListener('scroll', onScroll);
    };
  }, [pageEls]);

  const goToPage = (i: number) => {
    const p = pageEls[i];
    const scroller = scrollRef.current;
    if (!p || !scroller) return;
    const delta = p.el.getBoundingClientRect().top + p.top * zoom - scroller.getBoundingClientRect().top;
    scroller.scrollTo({ top: scroller.scrollTop + delta - 8, behavior: 'smooth' });
    setCurrentPageIdx(i);
  };

  // Esc 키 모달 닫기
  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      } else if ((e.ctrlKey || e.metaKey) && e.code === 'KeyP') {
        // Ctrl+P: 웹 화면 대신 이 문서만 인쇄
        e.preventDefault();
        e.stopPropagation();
        handlePrintRef.current?.();
      }
    };
    window.addEventListener('keydown', handleKeyDown, true);
    return () => window.removeEventListener('keydown', handleKeyDown, true);
  }, [isOpen, onClose]);

  // 보기 영역 위 Ctrl+휠은 브라우저 대신 문서 배율만 바꾼다 (버튼과 같은 범위)
  useCtrlWheelZoom(scrollRef, setZoom, { min: 0.6, max: 1.8, enabled: isOpen });

  if (!isOpen) return null;

  return (
    <div className={floating.modalWrapperClass}>
      {/* 팝업 컨테이너 */}
      <div {...floating.windowContainerProps}>
        {/* 상단 툴바 헤더 */}
        <div 
          {...floating.headerProps}
          className="px-4 py-3 bg-slate-900/95 border-b border-slate-800 flex flex-wrap items-center justify-between gap-3 shrink-0"
        >
          <div className="flex items-center gap-2.5 min-w-0">
            <span className="p-1.5 rounded-lg bg-blue-500/10 text-blue-400 border border-blue-500/20">
              <FileText size={18} />
            </span>
            <div className="truncate">
              <div className="flex items-center gap-2">
                <h2 className="text-sm md:text-base font-bold text-slate-100 truncate" title={title}>
                  {title}
                </h2>
                <span className="text-[10px] px-1.5 py-0.5 rounded bg-blue-500/10 text-blue-300 border border-blue-500/20 font-bold uppercase shrink-0">
                  Word DOCX
                </span>
              </div>
            </div>
          </div>

          {/* 중앙 확대/축소 컨트롤 */}
          <div className="flex items-center gap-1 bg-slate-950 border border-slate-800 rounded-lg p-0.5 text-xs text-slate-300">
            <button
              type="button"
              onClick={() => setZoom((prev) => Math.max(0.6, prev - 0.1))}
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
              onClick={() => setZoom((prev) => Math.min(1.8, prev + 0.1))}
              className="p-1 hover:text-white hover:bg-slate-800 rounded"
              title="확대"
            >
              <ZoomIn size={13} />
            </button>
            <button
              type="button"
              onClick={() => setZoom(1.0)}
              className="p-1 hover:text-white hover:bg-slate-800 rounded"
              title="100% 기본 크기"
            >
              <RotateCcw size={12} />
            </button>
          </div>

          {/* 우측 액션 버튼들 */}
          <div className="flex flex-wrap items-center gap-1.5 sm:shrink-0">
            {onOpenEditor && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenEditor();
                }}
                className="px-2.5 py-1.5 bg-blue-600/20 hover:bg-blue-600/30 text-blue-300 border border-blue-500/30 rounded-lg text-xs font-semibold flex items-center gap-1.5 transition-colors active:scale-95"
                title="웹에서 워드 문서 직접 편집"
              >
                <Edit3 size={13} />
                <span>문서 직접 편집</span>
              </button>
            )}

            <button
              type="button"
              onClick={handleCopyText}
              className="px-2.5 py-1.5 bg-slate-800 hover:bg-slate-750 text-slate-200 rounded-lg text-xs font-medium border border-slate-700 flex items-center gap-1.5 transition-colors active:scale-95"
              title="문서 본문 텍스트 복사"
            >
              {copied ? <Check size={13} className="text-emerald-400" /> : <Copy size={13} />}
              <span>{copied ? '복사됨!' : '텍스트 복사'}</span>
            </button>

            {onImportText && (
              <button
                type="button"
                onClick={handleImport}
                className="px-2.5 py-1.5 bg-indigo-600/30 hover:bg-indigo-600 text-indigo-200 hover:text-white rounded-lg text-xs font-semibold border border-indigo-500/40 flex items-center gap-1.5 transition-colors active:scale-95"
                title="워드 문서 내용을 마크다운으로 메모 본문에 가져오기"
              >
                <span>📝 메모로 가져오기</span>
              </button>
            )}

            <button
              type="button"
              onClick={(e) => handlePrint(e.currentTarget.ownerDocument)}
              disabled={isPrinting || isLoading}
              className="px-2.5 py-1.5 bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 rounded-lg text-xs font-medium flex items-center gap-1 transition-colors disabled:opacity-50"
              title="이 워드 문서만 인쇄합니다 (단축키: Ctrl+P)"
            >
              {isPrinting ? <Loader2 size={14} className="animate-spin" /> : <Printer size={14} />}
              <span className="hidden sm:inline">인쇄</span>
            </button>

            <button
              type="button"
              onClick={handleDownload}
              className="p-1.5 bg-slate-800 hover:bg-slate-700 text-slate-300 hover:text-white rounded-lg border border-slate-700 transition-colors"
              title="파일 다운로드"
            >
              <Download size={15} />
            </button>

            {floating.toggleFloatingButton}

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

        {/* 본문: 왼쪽 쪽 썸네일 + 오른쪽 워드 용지 */}
        <div className="flex-1 flex min-h-0">
        {!isLoading && !errorMessage && pageEls.length > 0 && (
          <PageThumbnailSidebar
            storageKey="docx-viewer"
            count={pageEls.length}
            current={currentPageIdx}
            onSelect={goToPage}
            renderThumb={(i) => <DomCloneThumb source={pageEls[i].el} sliceTop={pageEls[i].top} sliceHeight={pageEls[i].height} />}
            footnote="워드 쪽 나눔은 화면 기준 추정이라 실제 인쇄 쪽과 조금 다를 수 있습니다."
          />
        )}
        {/* 메인 뷰어 영역 (워드 용지 스타일) */}
        <div ref={scrollRef} className="flex-1 min-w-0 overflow-auto bg-slate-950 p-4 flex flex-col items-center">
          {isLoading && (
            <div className="flex items-center justify-center gap-2 py-20 text-slate-400 text-xs">
              <Loader2 size={16} className="animate-spin text-blue-500" />
              <span>워드(DOCX) 문서를 렌더링하는 중입니다...</span>
            </div>
          )}

          {errorMessage && (
            <div className="p-4 bg-rose-950/40 border border-rose-500/30 rounded-xl text-center text-xs text-rose-300 max-w-md my-10">
              {errorMessage}
            </div>
          )}

          {/* docx-preview가 렌더링할 컨테이너 */}
          <div
            style={{
              transform: `scale(${zoom})`,
              transformOrigin: 'top center',
              transition: 'transform 0.1s ease-out',
            }}
            className="w-full flex justify-center py-2"
          >
            <div
              ref={containerRef}
              className="docx-render-wrapper w-full max-w-[850px] select-text flex flex-col items-center"
            ></div>
          </div>
        </div>
        </div>

        {/* 하단 안내 바 */}
        <div className="px-4 py-2 bg-slate-900 border-t border-slate-800 flex items-center justify-between text-[11px] text-slate-400">
          <span>워드 문서 레이아웃, 표, 이미지 및 서식이 원본 규격으로 렌더링됩니다.</span>
          <span className="hidden sm:inline">문서 내용 전체를 메모에 넣으려면 [📝 메모로 가져오기]를 누르세요.</span>
        </div>

        {floating.resizeHandle}
      </div>
    </div>
  );
};
