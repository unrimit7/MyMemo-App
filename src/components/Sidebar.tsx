import React, { useState, useMemo, useEffect, useRef } from 'react';
import type { Project, GitHubConfig } from '../types';
import { 
  Folder, 
  FolderPlus, 
  Lock, 
  Settings, 
  RefreshCw, 
  CheckCircle2, 
  AlertCircle,
  X,
  FileText,
  Download,
  ChevronRight,
  ChevronDown,
  Pencil,
  PanelLeftClose,
  Calendar,
  ArrowUpDown,
  GripVertical,
  Palette,
  BookOpen
} from 'lucide-react';
import { type AppTheme, THEME_OPTIONS } from '../types';

interface SidebarProps {
  projects: Project[];
  activeProjectId: string;
  currentTheme?: AppTheme;
  onCycleTheme?: () => void;
  onSelectProject: (id: string) => void;
  onCreateProject: (name: string, isLocalOnly: boolean, parentId?: string | null) => void;
  onDeleteProject: (id: string) => void;
  onRenameProject: (id: string, newName: string, isLocalOnly?: boolean) => void;
  onMoveProject?: (draggedId: string, targetId: string, position: 'before' | 'after' | 'inside') => void;
  onSortProjects?: (sortType: 'name-asc' | 'name-desc' | 'created-desc' | 'created-asc') => void;
  noteCounts: Record<string, number>;
  gitHubConfig: GitHubConfig | null;
  onOpenSettings: () => void;
  onOpenGuide?: () => void;
  onSync: () => void;
  isSyncing: boolean;
  isOpenMobile: boolean;
  onCloseMobile: () => void;
  onInstallApp?: () => void;
  canInstall?: boolean;
  externalAddTarget?: { parentId: string | null; key: number } | null;
  onDropFilesToProject?: (projectId: string, files: FileList) => void;
  onMoveNoteToProject?: (noteId: string, projectId: string) => void;
  isCollapsed?: boolean;
  onToggleCollapse?: () => void;
  pendingCount?: number;
  isCalendarActive?: boolean;
  onOpenCalendar?: () => void;
  width?: number;
  isResizing?: boolean;
  otherTabsCount?: number;
}

export const Sidebar: React.FC<SidebarProps> = ({
  projects,
  activeProjectId,
  onSelectProject,
  onCreateProject,
  onDeleteProject,
  onRenameProject,
  onMoveProject,
  onSortProjects,
  noteCounts,
  gitHubConfig,
  onOpenSettings,
  onOpenGuide,
  onSync,
  isSyncing,
  isOpenMobile,
  onCloseMobile,
  onInstallApp,
  canInstall,
  externalAddTarget,
  onDropFilesToProject,
  onMoveNoteToProject,
  isCollapsed,
  onToggleCollapse,
  pendingCount,
  isCalendarActive,
  onOpenCalendar,
  width,
  isResizing,
  otherTabsCount = 0,
  currentTheme = 'navy',
  onCycleTheme,
}) => {
  // 드래그 오버 중인 폴더 ID 및 위치 정보
  const [dragOverFolderId, setDragOverFolderId] = useState<string | null>(null);
  const [draggedFolderId, setDraggedFolderId] = useState<string | null>(null);
  const [dragOverInfo, setDragOverInfo] = useState<{ id: string; position: 'before' | 'after' | 'inside' } | null>(null);

  // 폴더 정렬 메뉴 열림 상태
  const [isSortMenuOpen, setIsSortMenuOpen] = useState(false);
  const sortMenuRef = useRef<HTMLDivElement>(null);

  // 정렬 메뉴 외부 클릭 시 닫기
  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (sortMenuRef.current && !sortMenuRef.current.contains(e.target as Node)) {
        setIsSortMenuOpen(false);
      }
    };
    if (isSortMenuOpen) {
      document.addEventListener('mousedown', handleClickOutside);
      return () => document.removeEventListener('mousedown', handleClickOutside);
    }
  }, [isSortMenuOpen]);

  // 새 폴더 모달/인라인 상태
  const [addingTarget, setAddingTarget] = useState<{ parentId: string | null; isOpen: boolean }>({
    parentId: null,
    isOpen: false,
  });
  const [newProjectName, setNewProjectName] = useState('');
  const [newIsLocalOnly, setNewIsLocalOnly] = useState(false);

  // 폴더 정보(이름 및 동기화 방식) 수정 팝업 상태
  const [renamingTarget, setRenamingTarget] = useState<{ id: string; name: string; isLocalOnly: boolean } | null>(null);
  const [renameInputValue, setRenameInputValue] = useState('');
  const [renameIsLocalOnly, setRenameIsLocalOnly] = useState(false);

  // 외부(NoteList)에서 하위 폴더 생성 트리거 시 폼 열기
  useEffect(() => {
    if (externalAddTarget) {
      setAddingTarget({ parentId: externalAddTarget.parentId, isOpen: true });
      const parent = projects.find((p) => p.id === externalAddTarget.parentId);
      if (parent) setNewIsLocalOnly(parent.isLocalOnly);
    }
  }, [externalAddTarget, projects]);

  // 펼쳐진 폴더 ID 세트
  const [expandedFolders, setExpandedFolders] = useState<Set<string>>(new Set());

  // 폴더 접기/펼치기 토글
  const toggleFolder = (id: string, e: React.MouseEvent) => {
    e.stopPropagation();
    setExpandedFolders((prev) => {
      const next = new Set(prev);
      if (next.has(id)) {
        next.delete(id);
      } else {
        next.add(id);
      }
      return next;
    });
  };

  // 자기 자신의 자손(하위) 폴더인지 확인
  const isDescendant = (ancestorId: string, checkId: string): boolean => {
    let curr = projects.find((p) => p.id === checkId);
    while (curr && curr.parentId) {
      if (curr.parentId === ancestorId) return true;
      const nextId: string = curr.parentId;
      curr = projects.find((p) => p.id === nextId);
    }
    return false;
  };

  // 각 프로젝트의 depth 계산 맵
  const projectDepthMap = useMemo(() => {
    const depthMap: Record<string, number> = {};
    const getDepth = (id: string): number => {
      if (depthMap[id] !== undefined) return depthMap[id];
      const p = projects.find((proj) => proj.id === id);
      if (!p || !p.parentId) {
        depthMap[id] = 0;
        return 0;
      }
      const d = getDepth(p.parentId) + 1;
      depthMap[id] = d;
      return d;
    };
    projects.forEach((p) => getDepth(p.id));
    return depthMap;
  }, [projects]);

  // 트리 구조 빌드 (order 순서 정렬 반영)
  const projectTree = useMemo(() => {
    const rootProjects: Project[] = [];
    const childrenMap: Record<string, Project[]> = {};

    const sortProjects = (a: Project, b: Project) => {
      const orderA = a.order !== undefined ? a.order : 999999;
      const orderB = b.order !== undefined ? b.order : 999999;
      if (orderA !== orderB) return orderA - orderB;
      return a.createdAt.localeCompare(b.createdAt);
    };

    const sortedProjects = [...projects].sort(sortProjects);

    sortedProjects.forEach((p) => {
      if (!p.parentId) {
        rootProjects.push(p);
      } else {
        if (!childrenMap[p.parentId]) childrenMap[p.parentId] = [];
        childrenMap[p.parentId].push(p);
      }
    });

    return { rootProjects, childrenMap };
  }, [projects]);

  const handleAddSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newProjectName.trim()) return;
    onCreateProject(newProjectName.trim(), newIsLocalOnly, addingTarget.parentId);
    
    if (addingTarget.parentId) {
      setExpandedFolders((prev) => new Set(prev).add(addingTarget.parentId!));
    }

    setNewProjectName('');
    setNewIsLocalOnly(false);
    setAddingTarget({ parentId: null, isOpen: false });
  };

  const handleRenameSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!renamingTarget || !renameInputValue.trim()) return;
    onRenameProject(renamingTarget.id, renameInputValue.trim(), renameIsLocalOnly);
    setRenamingTarget(null);
  };

  const totalNotes = Object.values(noteCounts).reduce((a, b) => a + b, 0);

  // 재귀적 폴더 렌더링 함수
  const renderProjectNode = (project: Project, depth: number) => {
    const children = projectTree.childrenMap[project.id] || [];
    const hasChildren = children.length > 0;
    const isExpanded = expandedFolders.has(project.id);
    const isSelected = activeProjectId === project.id;
    const count = noteCounts[project.id] || 0;

    const isCurrentDragged = draggedFolderId === project.id;
    const isDragTarget = dragOverInfo?.id === project.id;
    const dragPosition = isDragTarget ? dragOverInfo.position : null;
    const isFileDragOver = dragOverFolderId === project.id;

    return (
      <div 
        key={project.id} 
        className={`flex flex-col select-none transition-all ${isCurrentDragged ? 'opacity-40' : ''}`}
        draggable={true}
        onDragStart={(e) => {
          e.stopPropagation();
          e.dataTransfer.setData('text/mymemo-folder-id', project.id);
          e.dataTransfer.effectAllowed = 'move';
          setDraggedFolderId(project.id);
        }}
        onDragEnd={() => {
          setDraggedFolderId(null);
          setDragOverInfo(null);
          setDragOverFolderId(null);
        }}
        onDragOver={(e) => {
          e.preventDefault();
          e.stopPropagation();

          // 메모 카드를 폴더 위로 끌어온 경우
          if (e.dataTransfer.types.includes('text/mymemo-note-id')) {
            e.dataTransfer.dropEffect = 'move';
            if (dragOverFolderId !== project.id) setDragOverFolderId(project.id);
            return;
          }

          // 외부 파일 드롭 처리
          if (e.dataTransfer.types.includes('Files') && !draggedFolderId) {
            setDragOverFolderId(project.id);
            return;
          }

          if (!draggedFolderId || draggedFolderId === project.id) return;
          if (isDescendant(draggedFolderId, project.id)) return;

          // 펼쳐진 하위 폴더까지 포함한 전체 높이가 아니라 폴더 한 줄의 높이로 위치를 계산한다
          const row = e.currentTarget.querySelector(':scope > [data-folder-row]') as HTMLElement | null;
          const rect = (row ?? e.currentTarget).getBoundingClientRect();
          if (e.clientY < rect.top || e.clientY > rect.bottom) {
            // 하위 폴더 사이 빈틈 등 폴더 줄 밖이면 드롭 대상으로 잡지 않는다
            if (dragOverInfo?.id === project.id) setDragOverInfo(null);
            return;
          }
          const relY = (e.clientY - rect.top) / rect.height;

          let position: 'before' | 'after' | 'inside';
          if (relY < 0.25) {
            position = 'before';
          } else if (relY > 0.75) {
            position = 'after';
          } else {
            position = 'inside';
          }

          setDragOverInfo({ id: project.id, position });
        }}
        onDragLeave={(e) => {
          e.preventDefault();
          e.stopPropagation();
          if (e.currentTarget.contains(e.relatedTarget as Node)) return;
          if (dragOverFolderId === project.id) setDragOverFolderId(null);
          if (dragOverInfo?.id === project.id) setDragOverInfo(null);
        }}
        onDrop={(e) => {
          e.preventDefault();
          e.stopPropagation();

          const noteId = e.dataTransfer.getData('text/mymemo-note-id');
          if (noteId) {
            setDragOverFolderId(null);
            onMoveNoteToProject?.(noteId, project.id);
            return;
          }

          if (e.dataTransfer.files && e.dataTransfer.files.length > 0 && onDropFilesToProject) {
            setDragOverFolderId(null);
            onDropFilesToProject(project.id, e.dataTransfer.files);
            return;
          }

          const droppedId = e.dataTransfer.getData('text/mymemo-folder-id') || draggedFolderId;
          if (droppedId && droppedId !== project.id && dragOverInfo && onMoveProject) {
            onMoveProject(droppedId, project.id, dragOverInfo.position);
            if (dragOverInfo.position === 'inside') {
              setExpandedFolders((prev) => new Set(prev).add(project.id));
            }
          }

          setDragOverFolderId(null);
          setDragOverInfo(null);
          setDraggedFolderId(null);
        }}
      >
        {/* 'before' 위치 드롭 인디케이터 (상단 파란 가이드선) */}
        {dragPosition === 'before' && (
          <div className="h-1 bg-indigo-500 rounded-full my-0.5 shadow-md shadow-indigo-500/50 animate-pulse ml-2" />
        )}

        <div
          data-folder-row
          className={`group flex items-center justify-between rounded-lg text-sm transition-all pr-1.5 relative cursor-grab active:cursor-grabbing ${
            dragPosition === 'inside' || isFileDragOver
              ? 'bg-indigo-600/30 border-2 border-dashed border-indigo-400 text-white font-bold ring-2 ring-indigo-500/20'
              : isSelected
                ? 'bg-slate-800 text-white font-medium shadow-sm'
                : 'text-slate-300 hover:bg-slate-900/80 hover:text-slate-100'
          }`}
          // 깊은 폴더가 사이드바 밖으로 밀리지 않도록 줄 안쪽 들여쓰기는 2단계까지만 늘린다
          style={{ paddingLeft: `${Math.min(depth, 2) * 14 + 4}px` }}
        >
          {/* 드래그 그립 핸들 (호버 시 표시) */}
          <div 
            className="text-slate-600 group-hover:text-slate-400 opacity-30 group-hover:opacity-100 shrink-0 transition-opacity mr-0.5" 
            title="드래그하여 순서 변경 또는 다른 폴더로 이동"
          >
            <GripVertical size={12} />
          </div>

          {/* 폴더 접기/펼치기 아이콘 */}
          <button
            type="button"
            onClick={(e) => toggleFolder(project.id, e)}
            className={`p-1 text-slate-500 hover:text-slate-300 rounded ${
              hasChildren ? 'visible' : 'invisible w-4'
            }`}
          >
            {isExpanded ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
          </button>

          {/* 폴더 클릭 (메모 목록 선택) */}
          <button
            type="button"
            onClick={() => {
              onSelectProject(project.id);
              onCloseMobile();
            }}
            className="flex-1 flex items-center justify-between py-2 pr-2 truncate text-left"
          >
            <div className="flex items-center gap-1.5 truncate">
              {project.isLocalOnly ? (
                <Lock size={14} className="text-amber-400 shrink-0" />
              ) : (
                <Folder size={14} className="text-indigo-400 shrink-0" />
              )}
              <span className="truncate text-xs md:text-sm">{project.name}</span>
              {dragPosition === 'inside' && (
                <span className="text-[10px] bg-indigo-500 text-white px-1.5 py-0.2 rounded font-semibold ml-1 shrink-0 animate-in fade-in">
                  ↳ 하위로 이동
                </span>
              )}
            </div>
            <span className="text-[11px] text-slate-500 font-mono shrink-0 pl-1">
              {count}
            </span>
          </button>

          {/* 상시 표시 액션: 하위 폴더 추가 & 이름 수정 & 삭제 */}
          {/* 3단계 이하 깊은 폴더는 마우스 환경에서 올렸을 때만 보여 폴더 이름 자리를 확보한다 (터치 기기는 항상 표시) */}
          <div className={`flex items-center opacity-70 group-hover:opacity-100 transition-opacity gap-1 shrink-0 ${
            depth >= 2 ? 'pointer-fine:hidden pointer-fine:group-hover:flex' : ''
          }`}>
            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                setAddingTarget({ parentId: project.id, isOpen: true });
                setNewIsLocalOnly(project.isLocalOnly);
              }}
              className="p-1.5 text-slate-400 hover:text-indigo-300 hover:bg-slate-700/60 rounded-md transition-colors"
              title={`${project.name}의 하위 폴더 추가`}
            >
              <FolderPlus size={14} />
            </button>

            {/* 폴더 이름 수정 버튼 (기본 폴더 제외) */}
            {project.id !== 'proj-default' && (
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  setRenamingTarget({ id: project.id, name: project.name, isLocalOnly: !!project.isLocalOnly });
                  setRenameInputValue(project.name);
                  setRenameIsLocalOnly(!!project.isLocalOnly);
                }}
                className="p-1.5 text-slate-400 hover:text-amber-300 hover:bg-slate-700/60 rounded-md transition-colors"
                title="폴더 정보 수정 (이름 및 기기 전용 여부)"
              >
                <Pencil size={13} />
              </button>
            )}

            {project.id !== 'proj-default' && (
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  onDeleteProject(project.id);
                }}
                className="p-1.5 text-slate-500 hover:text-rose-400 hover:bg-slate-700/60 rounded-md transition-colors"
                title="폴더 삭제"
              >
                <X size={14} />
              </button>
            )}
          </div>
        </div>

        {/* 'after' 위치 드롭 인디케이터 (하단 파란 가이드선) */}
        {dragPosition === 'after' && (
          <div className="h-1 bg-indigo-500 rounded-full my-0.5 shadow-md shadow-indigo-500/50 animate-pulse ml-2" />
        )}

        {/* 하위 폴더 렌더링 (펼쳐졌을 때) */}
        {hasChildren && isExpanded && (
          <div className={`border-l border-slate-800/60 ${depth >= 1 ? 'ml-2' : 'ml-4'} space-y-0.5 my-0.5`}>
            {children.map((child) => renderProjectNode(child, depth + 1))}
          </div>
        )}
      </div>
    );
  };

  const targetParent = projects.find((p) => p.id === addingTarget.parentId);
  const targetParentDepth = addingTarget.parentId ? projectDepthMap[addingTarget.parentId] : -1;

  return (
    <>
      {isOpenMobile && (
        <div 
          className="fixed inset-0 bg-black/60 z-40 md:hidden backdrop-blur-sm"
          onClick={onCloseMobile}
        />
      )}

      {/* 폴더 정보 수정 모달 팝업 */}
      {renamingTarget && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/70 backdrop-blur-sm animate-in fade-in duration-150">
          <form 
            onSubmit={handleRenameSubmit}
            className="bg-slate-900 border border-slate-800 rounded-2xl w-full max-w-sm shadow-2xl p-5 text-slate-100 space-y-4 animate-in zoom-in-95 duration-150"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center gap-2.5">
              <div className="p-2 rounded-xl bg-amber-500/10 text-amber-400 border border-amber-500/20">
                <Pencil size={18} />
              </div>
              <div>
                <h3 className="text-sm font-bold text-slate-100">폴더 정보 수정</h3>
                <p className="text-xs text-slate-400">폴더 이름과 동기화 방식을 변경합니다.</p>
              </div>
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-300 mb-1">폴더 이름</label>
              <input
                type="text"
                value={renameInputValue}
                onChange={(e) => setRenameInputValue(e.target.value)}
                className="w-full bg-slate-950 border border-slate-700 rounded-xl px-3 py-2 text-xs text-slate-100 focus:outline-none focus:border-indigo-500"
                autoFocus
              />
            </div>

            {/* 기기 전용(GitHub 미동기화) 토글 체크박스 */}
            <div className="pt-2 border-t border-slate-800/80 space-y-1">
              <label className="flex items-center gap-2 text-xs text-slate-300 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={renameIsLocalOnly}
                  onChange={(e) => setRenameIsLocalOnly(e.target.checked)}
                  className="accent-amber-500 rounded w-4 h-4 cursor-pointer"
                />
                <span className="flex items-center gap-1 font-semibold text-slate-200">
                  <Lock size={13} className="text-amber-400" />
                  기기 전용 (GitHub 미동기화)
                </span>
              </label>
              <p className="text-[11px] text-slate-400 pl-6 leading-relaxed">
                {renameIsLocalOnly ? (
                  <span className="text-amber-300 font-medium">
                    🔒 이 폴더 및 모든 하위 폴더/메모는 GitHub로 동기화되지 않고 이 기기에만 안전하게 보관됩니다.
                  </span>
                ) : (
                  <span>
                    📁 GitHub 클라우드 저장소와 안전하게 양방향 동기화됩니다.
                  </span>
                )}
              </p>
            </div>

            <div className="flex justify-end gap-2 pt-2 border-t border-slate-800">
              <button
                type="button"
                onClick={() => setRenamingTarget(null)}
                className="px-3 py-1.5 text-xs text-slate-400 hover:text-slate-200 font-medium"
              >
                취소
              </button>
              <button
                type="submit"
                className="px-4 py-1.5 text-xs bg-indigo-600 hover:bg-indigo-500 text-white font-semibold rounded-xl transition-all shadow-md shadow-indigo-600/20 active:scale-95"
              >
                수정 완료
              </button>
            </div>
          </form>
        </div>
      )}

      <aside 
        style={width ? { width: `${width}px` } : undefined}
        className={`
          fixed md:static inset-y-0 left-0 z-50
          ${!width ? 'w-72' : 'w-72 md:w-auto'} bg-slate-950 border-r border-slate-800
          flex flex-col h-full shrink-0 min-h-0
          ${isResizing ? 'select-none transition-none' : 'transition-transform duration-200 ease-in-out'}
          ${isOpenMobile ? 'translate-x-0' : '-translate-x-full md:translate-x-0'}
          ${isCollapsed ? 'md:hidden' : 'md:flex'}
        `}
      >
        {/* 상단 타이틀 */}
        <div className="p-4 border-b border-slate-800 flex items-center justify-between">
          <div>
            <h1 className="font-bold text-slate-100 text-base leading-tight">MyMemo</h1>
            <p className="text-xs text-slate-400">계층형 폴더 & Private Sync</p>
          </div>
          <div className="flex items-center gap-1">
            {onToggleCollapse && (
              <button
                onClick={onToggleCollapse}
                className="hidden md:flex p-1.5 text-slate-400 hover:text-slate-100 hover:bg-slate-900 rounded-lg transition-colors"
                title="사이드바(폴더) 접기"
              >
                <PanelLeftClose size={18} />
              </button>
            )}
            <button 
              onClick={onCloseMobile}
              className="md:hidden text-slate-400 hover:text-white p-1 rounded-lg"
            >
              <X size={20} />
            </button>
          </div>
        </div>

        {/* 프로젝트 목록 헤더 */}
        <div className="px-4 py-3 flex items-center justify-between text-xs font-semibold text-slate-400 uppercase tracking-wider relative">
          <div className="flex items-center gap-1.5">
            <span>폴더 및 카테고리</span>
            {/* 정렬 메뉴 토글 버튼 */}
            <div className="relative" ref={sortMenuRef}>
              <button
                type="button"
                onClick={() => setIsSortMenuOpen((prev) => !prev)}
                className={`p-1 rounded hover:bg-slate-800 transition-colors ${
                  isSortMenuOpen ? 'text-indigo-400 bg-slate-800' : 'text-slate-400 hover:text-slate-200'
                }`}
                title="폴더 정렬 (가나다순, 최신순 등)"
              >
                <ArrowUpDown size={13} />
              </button>

              {isSortMenuOpen && (
                <div 
                  className="absolute left-0 top-full mt-1.5 w-44 bg-slate-900 border border-slate-700/90 rounded-xl shadow-2xl py-1.5 z-50 text-slate-200 animate-in fade-in zoom-in-95 duration-100 normal-case"
                >
                  <div className="px-3 py-1 text-[10px] font-bold text-slate-400 border-b border-slate-800/80 mb-1">
                    폴더 정렬 기준
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onSortProjects?.('name-asc');
                      setIsSortMenuOpen(false);
                    }}
                    className="w-full text-left px-3 py-1.5 text-xs hover:bg-indigo-600/20 hover:text-indigo-300 flex items-center justify-between transition-colors"
                  >
                    <span>🔤 가나다순 (A-Z)</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onSortProjects?.('name-desc');
                      setIsSortMenuOpen(false);
                    }}
                    className="w-full text-left px-3 py-1.5 text-xs hover:bg-indigo-600/20 hover:text-indigo-300 flex items-center justify-between transition-colors"
                  >
                    <span>🔤 가나다 역순 (Z-A)</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onSortProjects?.('created-desc');
                      setIsSortMenuOpen(false);
                    }}
                    className="w-full text-left px-3 py-1.5 text-xs hover:bg-indigo-600/20 hover:text-indigo-300 flex items-center justify-between transition-colors"
                  >
                    <span>⏱️ 최신 생성순</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onSortProjects?.('created-asc');
                      setIsSortMenuOpen(false);
                    }}
                    className="w-full text-left px-3 py-1.5 text-xs hover:bg-indigo-600/20 hover:text-indigo-300 flex items-center justify-between transition-colors"
                  >
                    <span>📅 과거 생성순</span>
                  </button>
                </div>
              )}
            </div>
          </div>

          <button
            onClick={() => setAddingTarget({ parentId: null, isOpen: !addingTarget.isOpen })}
            className="text-indigo-400 hover:text-indigo-300 flex items-center gap-1 font-normal capitalize hover:bg-slate-900 px-2 py-1 rounded"
            title="최상위 메인 폴더 추가"
          >
            <FolderPlus size={14} />
            <span>메인 추가</span>
          </button>
        </div>

        {/* 새 폴더 추가 폼 */}
        {addingTarget.isOpen && (
          <form onSubmit={handleAddSubmit} className="p-3 mx-3 mb-2 bg-slate-900 border border-slate-700/80 rounded-lg space-y-2 animate-in fade-in duration-150">
            <div className="text-[11px] text-slate-400 font-medium">
              {targetParent ? (
                <span>
                  📁 <strong className="text-indigo-300">{targetParent.name}</strong> 의 하위 폴더 생성 (
                  {targetParentDepth + 1}단계)
                </span>
              ) : (
                <span>📁 최상위 메인 폴더 생성</span>
              )}
            </div>
            <input
              type="text"
              placeholder="폴더 이름 입력..."
              value={newProjectName}
              onChange={(e) => setNewProjectName(e.target.value)}
              className="w-full bg-slate-950 border border-slate-700 rounded px-2.5 py-1.5 text-xs text-slate-100 placeholder-slate-500 focus:outline-none focus:border-indigo-500"
              autoFocus
            />
            <label className="flex items-center gap-2 text-xs text-slate-300 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={newIsLocalOnly}
                onChange={(e) => setNewIsLocalOnly(e.target.checked)}
                className="accent-amber-500 rounded"
              />
              <span className="flex items-center gap-1">
                <Lock size={12} className="text-amber-400" />
                기기 전용 (GitHub 미동기화)
              </span>
            </label>
            <div className="flex gap-2 justify-end pt-1">
              <button
                type="button"
                onClick={() => setAddingTarget({ parentId: null, isOpen: false })}
                className="px-2 py-1 text-xs text-slate-400 hover:text-slate-200"
              >
                취소
              </button>
              <button
                type="submit"
                className="px-2.5 py-1 text-xs bg-indigo-600 hover:bg-indigo-500 text-white rounded font-medium"
              >
                생성
              </button>
            </div>
          </form>
        )}

        {/* 폴더 리스트 */}
        <div className="flex-1 min-h-0 overflow-y-auto px-2 space-y-1">
          {/* 전체 메모 보기 */}
          <button
            onClick={() => {
              onSelectProject('ALL');
              onCloseMobile();
            }}
            className={`w-full flex items-center justify-between px-3 py-2 rounded-lg text-sm font-medium transition-colors ${
              !isCalendarActive && activeProjectId === 'ALL'
                ? 'bg-indigo-600/20 text-indigo-300 border border-indigo-500/30'
                : 'text-slate-300 hover:bg-slate-900 hover:text-slate-100'
            }`}
          >
            <div className="flex items-center gap-2.5">
              <FileText size={16} className="text-indigo-400" />
              <span>전체 메모</span>
            </div>
            <span className="text-xs bg-slate-800 text-slate-400 px-1.5 py-0.5 rounded-full font-mono">
              {totalNotes}
            </span>
          </button>

          {/* 📅 캘린더 / 일정 보기 */}
          <button
            onClick={() => {
              onOpenCalendar?.();
              onCloseMobile();
            }}
            className={`w-full flex items-center justify-between px-3 py-2 rounded-lg text-sm font-medium transition-colors ${
              isCalendarActive
                ? 'bg-indigo-600/25 text-indigo-300 border border-indigo-500/40 shadow-sm'
                : 'text-slate-300 hover:bg-slate-900 hover:text-slate-100'
            }`}
          >
            <div className="flex items-center gap-2.5">
              <Calendar size={16} className="text-rose-400" />
              <span className="font-semibold">캘린더 / 일정</span>
            </div>
            <span className="text-[10px] bg-rose-500/10 text-rose-300 border border-rose-500/25 px-1.5 py-0.5 rounded-md font-mono">
              View
            </span>
          </button>

          {/* 하위 폴더 드래그 중일 때 최상위로 꺼낼 수 있는 드롭 영역 */}
          {draggedFolderId && projects.find((p) => p.id === draggedFolderId)?.parentId && (
            <div
              onDragOver={(e) => {
                e.preventDefault();
                e.stopPropagation();
                setDragOverInfo({ id: 'ROOT', position: 'inside' });
              }}
              onDragLeave={(e) => {
                e.preventDefault();
                e.stopPropagation();
                if (dragOverInfo?.id === 'ROOT') setDragOverInfo(null);
              }}
              onDrop={(e) => {
                e.preventDefault();
                e.stopPropagation();
                if (draggedFolderId && onMoveProject) {
                  onMoveProject(draggedFolderId, 'ROOT', 'inside');
                }
                setDragOverInfo(null);
                setDraggedFolderId(null);
              }}
              className={`p-2.5 rounded-xl border-2 border-dashed text-center text-xs font-semibold transition-all my-1.5 animate-in fade-in zoom-in-95 duration-150 ${
                dragOverInfo?.id === 'ROOT'
                  ? 'border-indigo-400 bg-indigo-600/30 text-white shadow-lg ring-2 ring-indigo-500/30'
                  : 'border-slate-700 bg-slate-900/80 text-slate-300 hover:border-slate-500'
              }`}
            >
              <span>📂 여기에 놓으면 최상위 메인 폴더로 꺼내기</span>
            </div>
          )}

          {/* 최상위 폴더부터 재귀 렌더링 */}
          {projectTree.rootProjects.map((proj) => renderProjectNode(proj, 0))}
        </div>

        {/* 하단 동기화 및 설정 바 */}
        <div className="p-3 border-t border-slate-800 bg-slate-950/80 space-y-2">
          {canInstall && onInstallApp && (
            <button
              onClick={onInstallApp}
              className="w-full flex items-center justify-center gap-2 py-2 px-3 rounded-lg text-xs font-semibold bg-indigo-600/20 hover:bg-indigo-600/30 text-indigo-300 border border-indigo-500/40 transition-all shadow-sm active:scale-98"
            >
              <Download size={14} className="text-indigo-400" />
              <span>이 기기에 앱 설치</span>
            </button>
          )}

          {/* 멀티 창/탭 실시간 연동 표시 배지 */}
          {otherTabsCount !== undefined && otherTabsCount > 0 && !isCollapsed && (
            <div 
              title="같은 PC에서 여러 창/탭이 열려 있으며, 실시간으로 데이터가 상호 연동되고 있습니다."
              className="flex items-center justify-center gap-1.5 py-1 px-2 mb-2 bg-emerald-950/40 border border-emerald-500/30 rounded-lg text-[11px] text-emerald-400 font-medium"
            >
              <span className="w-1.5 h-1.5 rounded-full bg-emerald-400 animate-pulse" />
              <span>멀티 창 연동 중 ({otherTabsCount + 1}개 창)</span>
            </div>
          )}

          <button
            onClick={onSync}
            disabled={isSyncing || !gitHubConfig?.isConnected}
            className={`w-full flex items-center justify-center gap-2 py-2 px-3 rounded-lg text-xs font-medium transition-all ${
              gitHubConfig?.isConnected
                ? 'bg-slate-800 hover:bg-slate-750 text-slate-200 border border-slate-700 active:scale-98'
                : 'bg-slate-900 text-slate-500 border border-slate-800 cursor-not-allowed'
            }`}
          >
            <RefreshCw size={14} className={isSyncing ? 'animate-spin text-indigo-400' : ''} />
            <span>
              {isSyncing 
                ? 'GitHub 동기화 중...' 
                : gitHubConfig?.isConnected 
                  ? '지금 GitHub 동기화' 
                  : 'GitHub 미연결'}
            </span>
            {pendingCount !== undefined && pendingCount > 0 && !isSyncing && (
              <span className="px-1.5 py-0.5 text-[10px] bg-amber-500/20 text-amber-300 border border-amber-500/40 rounded-full font-bold ml-0.5">
                {pendingCount}
              </span>
            )}
          </button>

          <div className="flex items-center justify-between pt-1">
            <div className="flex items-center gap-1.5 text-xs text-slate-400 truncate pr-2">
              {gitHubConfig?.isConnected ? (
                <>
                  <CheckCircle2 size={13} className="text-emerald-400 shrink-0" />
                  <span className="truncate">{gitHubConfig.owner}/{gitHubConfig.repo}</span>
                </>
              ) : (
                <>
                  <AlertCircle size={13} className="text-amber-400 shrink-0" />
                  <span>설정 필요</span>
                </>
              )}
            </div>

            <div className="flex items-center gap-1">
              {onCycleTheme && (
                <button
                  type="button"
                  onClick={onCycleTheme}
                  className="p-1.5 text-slate-400 hover:text-indigo-400 hover:bg-slate-800 rounded-lg transition-colors"
                  title={`현재 테마: ${THEME_OPTIONS.find(t => t.id === currentTheme)?.name || '기본'} (클릭하여 다른 분위기로 변경)`}
                >
                  <Palette size={15} />
                </button>
              )}

              {onOpenGuide && (
                <button
                  type="button"
                  onClick={onOpenGuide}
                  className="p-1.5 text-slate-400 hover:text-indigo-300 hover:bg-slate-800 rounded-lg transition-colors"
                  title="사용가이드 & 종합 설명서 열기"
                >
                  <BookOpen size={15} />
                </button>
              )}

              <button
                onClick={onOpenSettings}
                className="p-1.5 text-slate-400 hover:text-slate-100 hover:bg-slate-800 rounded-lg transition-colors"
                title="설정 (테마 및 GitHub 동기화)"
              >
                <Settings size={16} />
              </button>
            </div>
          </div>
        </div>
      </aside>
    </>
  );
};
