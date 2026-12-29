import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import { normalizeHancellXlsx, readDigitWidth } from './univerAdapter';
import { colWidthToPx, localizeNumFmt, readSheetImages, rowHeightToPx, sheetMetrics, type SheetImage } from './excelMetrics';
import { resolveBytesFromDataOrUrl, isIdbBlobRef } from './attachmentStorage';

export interface ParsedSheetData {
  name: string;
  rows: (string | number)[][] ;
}

export interface CellMergeRange {
  s: { r: number; c: number };
  e: { r: number; c: number };
}

export interface CellMergeInfo {
  isOrigin: boolean;
  isCovered: boolean;
  rowSpan: number;
  colSpan: number;
}

export interface RichTextRun {
  text: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  size?: number;
}

export interface CellVisualInfo {
  value: string | number;
  formattedText?: string;
  richTextRuns?: RichTextRun[];
  isFormulaFallback?: boolean;
  numFmt?: string;
  rawType?: 'number' | 'date' | 'boolean' | 'error' | 'string';
  textColor?: string;      // 원본 지정 글자색 (예: '#ff0000'), 미지정 시 undefined -> 기본 #000000
  bgColor?: string;        // 원본 지정 배경색 (예: '#f7ebdd'), 미지정 시 undefined -> 기본 #ffffff
  bold?: boolean;
  italic?: boolean;
  fontName?: string;
  /** 글자 크기(pt) */
  fontSize?: number;
  valign?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
  align?: 'left' | 'center' | 'right';
  underline?: boolean;
  strike?: boolean;
  /** 셀에 맞춤 */
  shrink?: boolean;
  indent?: number;
  /** 글자 방향(도) 또는 세로쓰기 */
  rotation?: number | 'vertical';
  border?: {
    top?: boolean;
    bottom?: boolean;
    left?: boolean;
    right?: boolean;
    borderColor?: string;
    /** 변별 실제 테두리 종류와 색 (미리보기에 원본처럼 그리기 위함) */
    sides?: Partial<Record<'top' | 'bottom' | 'left' | 'right', { style: string; color?: string }>>;
  };
}

export interface ParsedWorkbook {
  sheetNames: string[];
  sheets: Record<string, (string | number)[][]>;
  cellStyles?: Record<string, CellVisualInfo[][]>;
  merges?: Record<string, CellMergeRange[]>;
  hasDetailedStyles?: boolean;
  /** 열 너비(px, 원본에 지정된 열만) */
  colWidths?: Record<string, (number | undefined)[]>;
  /** 행 높이(px, 원본에 지정된 행만) */
  rowHeights?: Record<string, (number | undefined)[]>;
  /** 숨긴 행·열 (0부터 시작하는 표 위치). 미리보기에서 엑셀처럼 보이지 않게 한다 */
  hiddenRows?: Record<string, number[]>;
  hiddenCols?: Record<string, number[]>;
  /** 시트 전체 모양 (기본 크기·격자선·그림). 원본 서식까지 읽은 경우에만 있다 */
  layouts?: Record<string, SheetLayout>;
  /** 시트별 인쇄 설정 (용지·방향·배율·여백 등) */
  printSetups?: Record<string, SheetPrintSetup>;
}

export interface SheetPrintSetup {
  paperSize?: number;
  orientation?: string;
  scale?: number;
  fitToPage?: boolean;
  fitToWidth?: number;
  fitToHeight?: number;
  horizontalCentered?: boolean;
  verticalCentered?: boolean;
  showGridLines?: boolean;
  /** 여백(인치) */
  margins?: { left: number; right: number; top: number; bottom: number; header: number; footer: number };
  printArea?: string;
  printTitlesRow?: string;
  /** 이 행(0부터) 앞에서 쪽을 나눈다 */
  rowBreaks?: number[];
  header?: string;
  footer?: string;
}

export interface SheetLayout {
  defaultColPx: number;
  defaultRowPx: number;
  showGridLines: boolean;
  images: SheetImage[];
}

const GRID_LINE = '1px solid #e2e8f0';

export interface CellLook {
  fontFamily: string;
  fontSize: string;
  lineHeight: string;
  padding: string;
  verticalAlign: 'top' | 'middle' | 'bottom';
  whiteSpace: 'pre' | 'pre-wrap';
  borderTop: string;
  borderBottom: string;
  borderLeft: string;
  borderRight: string;
}

/**
 * 셀 하나(병합이면 병합 영역 전체)를 엑셀·한셀처럼 보이게 하는 스타일. 메모 카드와 큰 화면 보기가 함께 쓴다.
 * 테두리는 맞닿은 옆 셀에만 지정돼 있어도 그려지므로 양쪽을 모두 본다.
 */
export function cellLook(
  styles: CellVisualInfo[][] | undefined,
  layout: SheetLayout,
  r: number,
  c: number,
  rowSpan = 1,
  colSpan = 1
): CellLook {
  const at = (y: number, x: number) => styles?.[y]?.[x];
  const v = at(r, c);
  const r1 = r + rowSpan - 1;
  const c1 = c + colSpan - 1;
  const none = layout.showGridLines ? GRID_LINE : 'none';
  const line = (
    own: CellVisualInfo | undefined,
    side: 'top' | 'bottom' | 'left' | 'right',
    next: CellVisualInfo | undefined,
    opposite: 'top' | 'bottom' | 'left' | 'right'
  ) => {
    const s = own?.border?.sides?.[side] || next?.border?.sides?.[opposite];
    return s ? borderCss(s.style, s.color) : none;
  };
  // 줄 바꿈이 없는 글자는 엑셀처럼 옆 빈칸으로 이어서 보여 준다. 옆 칸에 내용이 있으면 잘리지 않도록 줄을 바꾼다
  const next = at(r, c1 + 1);
  const spills = !v?.wrap && !v?.richTextRuns && v?.align === 'left' && !next?.formattedText;
  const font = (v?.fontName || '').replace(/["'<>;&\\]/g, '');
  return {
    fontFamily: `${font ? `'${font}', ` : ''}'Malgun Gothic', sans-serif`,
    fontSize: `${Math.round((((v?.fontSize || 11) * 96) / 72) * 10) / 10}px`,
    lineHeight: '1.25',
    padding: '0 2px',
    verticalAlign: v?.valign || 'bottom',
    whiteSpace: spills ? 'pre' : 'pre-wrap',
    borderTop: line(v, 'top', at(r - 1, c), 'bottom'),
    borderBottom: line(at(r1, c), 'bottom', at(r1 + 1, c), 'top'),
    borderLeft: line(v, 'left', at(r, c - 1), 'right'),
    borderRight: line(at(r, c1), 'right', next, 'left'),
  };
}

/** 그림이 시작하는 셀(병합이면 병합의 첫 셀)과 그 셀 안에서의 위치. 표 안에 그림을 겹쳐 그릴 때 쓴다 */
export function placeImages(
  parsed: ParsedWorkbook,
  sheetName: string,
  mergeMap: Map<string, CellMergeInfo>
): Map<string, { image: SheetImage; left: number; top: number }[]> {
  const out = new Map<string, { image: SheetImage; left: number; top: number }[]>();
  const layout = parsed.layouts?.[sheetName];
  if (!layout) return out;
  const hiddenRows = new Set(parsed.hiddenRows?.[sheetName] || []);
  const hiddenCols = new Set(parsed.hiddenCols?.[sheetName] || []);
  const before = (n: number, sizes: (number | undefined)[] | undefined, fallback: number, hidden: Set<number>) => {
    let total = 0;
    for (let i = 0; i < n; i++) if (!hidden.has(i)) total += sizes?.[i] ?? fallback;
    return total;
  };
  for (const image of layout.images) {
    let r = image.from.row;
    let c = image.from.column;
    if (mergeMap.get(`${r},${c}`)?.isCovered) {
      const m = parsed.merges?.[sheetName]?.find((x) => r >= x.s.r && r <= x.e.r && c >= x.s.c && c <= x.e.c);
      if (m) {
        r = m.s.r;
        c = m.s.c;
      }
    }
    while (hiddenRows.has(r)) r++;
    while (hiddenCols.has(c)) c++;
    const key = `${r},${c}`;
    const list = out.get(key) || [];
    list.push({
      image,
      left: image.left - before(c, parsed.colWidths?.[sheetName], layout.defaultColPx, hiddenCols),
      top: image.top - before(r, parsed.rowHeights?.[sheetName], layout.defaultRowPx, hiddenRows),
    });
    out.set(key, list);
  }
  return out;
}

/** 엑셀 테두리 종류 → 미리보기 CSS (격자선 1px보다 굵게 해 겹치는 선에서 항상 보이게) */
export function borderCss(style: string, color?: string): string {
  const c = color || '#000000';
  switch (style) {
    case 'thick':
      return `3px solid ${c}`;
    case 'medium':
      return `2px solid ${c}`;
    case 'double':
      return `3px double ${c}`;
    case 'mediumDashed':
    case 'mediumDashDot':
    case 'mediumDashDotDot':
    case 'slantDashDot':
      return `2px dashed ${c}`;
    case 'dashed':
    case 'dashDot':
    case 'dashDotDot':
      return `1.5px dashed ${c}`;
    case 'dotted':
    case 'hair':
      return `1.5px dotted ${c}`;
    default:
      return `1.5px solid ${c}`;
  }
}

/** 보이는 내용(값, 테두리, 배경색)이 있는 셀인지 */
function isVisibleCell(text: unknown, visual?: CellVisualInfo): boolean {
  if (text !== undefined && text !== null && String(text).trim() !== '') return true;
  if (!visual) return false;
  if (visual.bgColor) return true;
  if (visual.border && (visual.border.top || visual.border.bottom || visual.border.left || visual.border.right)) return true;
  return false;
}

/**
 * 특정 시트의 셀 병합(merges) 목록을 빠른 O(1) 좌표 조회가 가능한 맵으로 변환합니다.
 * key: `${r},${c}`
 */
export function buildMergeMap(merges: CellMergeRange[] = []): Map<string, CellMergeInfo> {
  const map = new Map<string, CellMergeInfo>();
  if (!merges || !Array.isArray(merges)) return map;

  for (const m of merges) {
    if (!m || !m.s || !m.e) continue;
    const minR = Math.min(m.s.r, m.e.r);
    const maxR = Math.max(m.s.r, m.e.r);
    const minC = Math.min(m.s.c, m.e.c);
    const maxC = Math.max(m.s.c, m.e.c);

    const rowSpan = maxR - minR + 1;
    const colSpan = maxC - minC + 1;

    if (rowSpan <= 1 && colSpan <= 1) continue;

    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        const key = `${r},${c}`;
        if (r === minR && c === minC) {
          map.set(key, { isOrigin: true, isCovered: false, rowSpan, colSpan });
        } else {
          map.set(key, { isOrigin: false, isCovered: true, rowSpan: 1, colSpan: 1 });
        }
      }
    }
  }

  return map;
}

export function dataUrlToUint8Array(dataOrUrl: string): Uint8Array {
  const commaIdx = dataOrUrl.indexOf(',');
  let base64 = commaIdx !== -1 ? dataOrUrl.slice(commaIdx + 1) : dataOrUrl;
  base64 = base64.replace(/\s+/g, '');
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export async function getBytesFromDataOrUrl(dataOrUrl: string): Promise<Uint8Array> {
  if (isIdbBlobRef(dataOrUrl) || dataOrUrl.startsWith('blob:') || dataOrUrl.startsWith('http:') || dataOrUrl.startsWith('https:')) {
    return resolveBytesFromDataOrUrl(dataOrUrl);
  }
  return dataUrlToUint8Array(dataOrUrl);
}

const excelCache = new Map<string, ParsedWorkbook>();

export function invalidateExcelCache(attId?: string) {
  if (attId) {
    for (const key of Array.from(excelCache.keys())) {
      if (key === attId || key.startsWith(`${attId}_`)) {
        excelCache.delete(key);
      }
    }
  } else {
    excelCache.clear();
  }
}

/**
 * Excel 일련번호(serial date) 계산: 1899-12-30 기준 일수
 */
export function excelSerialFromDate(d: Date): number {
  const utc = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate());
  const epoch = Date.UTC(1899, 11, 30);
  return Math.round((utc - epoch) / 86400000);
}

function parseDateOrNumber(val: any): number | null {
  if (val instanceof Date) return excelSerialFromDate(val);
  if (typeof val === 'number') return val;
  if (typeof val === 'string') {
    const d = new Date(val);
    if (!isNaN(d.getTime()) && /^\d{4}[-/.]/.test(val.trim())) {
      return excelSerialFromDate(d);
    }
    const num = Number(val.replace(/,/g, '').trim());
    if (!isNaN(num)) return num;
  }
  return null;
}

/**
 * 셀 표시 형식(numFmt) 포맷터
 * 섹션(양수;음수;0), 문자열 리터럴("원", "일"), 날짜/시간, 백분율, 천 단위 쉼표 지원
 * Date 객체의 toString() 노출 경로 원천 차단
 */
export function formatCellValue(val: any, numFmt?: string): string {
  if (val === undefined || val === null || val === '') return '';

  const cleanNumFmt = numFmt && numFmt.trim() !== '' && numFmt !== 'General' ? numFmt : undefined;

  // 1. Date 인스턴스인 경우
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return '';
    if (cleanNumFmt) {
      try {
        return XLSX.SSF.format(cleanNumFmt, val);
      } catch {
        // 폴백
      }
    }
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const d = String(val.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  // 2. 숫자(number)인 경우
  if (typeof val === 'number') {
    if (isNaN(val)) return '';
    if (cleanNumFmt) {
      try {
        return XLSX.SSF.format(cleanNumFmt, val);
      } catch {
        // 폴백
      }
    }
    return String(val);
  }

  // 3. 문자열(string)인 경우
  if (typeof val === 'string') {
    const trimmed = val.trim();

    // 날짜 문자열
    if (/^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}/.test(trimmed)) {
      const parsedD = new Date(trimmed);
      if (!isNaN(parsedD.getTime())) {
        if (cleanNumFmt) {
          try {
            return XLSX.SSF.format(cleanNumFmt, parsedD);
          } catch {
            // 폴백
          }
        }
        const y = parsedD.getFullYear();
        const m = String(parsedD.getMonth() + 1).padStart(2, '0');
        const d = String(parsedD.getDate()).padStart(2, '0');
        return `${y}-${m}-${d}`;
      }
    }

    // "Fri Nov 27 2026..." 형태의 문자열 자동 보정
    if (/^[A-Za-z]{3}\s+[A-Za-z]{3}\s+\d{1,2}\s+\d{4}/.test(trimmed)) {
      const parsedD = new Date(trimmed);
      if (!isNaN(parsedD.getTime())) {
        if (cleanNumFmt) {
          try {
            return XLSX.SSF.format(cleanNumFmt, parsedD);
          } catch {
            // 폴백
          }
        }
        const y = parsedD.getFullYear();
        const m = String(parsedD.getMonth() + 1).padStart(2, '0');
        const d = String(parsedD.getDate()).padStart(2, '0');
        return `${y}-${m}-${d}`;
      }
    }

    // 숫자형 문자열이고 numFmt가 지정된 경우
    if (cleanNumFmt && /^-?\d+(\.\d+)?$/.test(trimmed)) {
      try {
        return XLSX.SSF.format(cleanNumFmt, Number(trimmed));
      } catch {
        // 폴백
      }
    }

    return val;
  }

  return String(val);
}

// =============================================================================
// [화이트리스트 기반 안전한 수식 파서 & 계산기]
// 허용 문법:
//   - 숫자 리터럴
//   - 셀 참조: $A$1, A1, $A1, A$1 (동일 시트 참조만 허용)
//   - 연산자: +, -, *, /, 단항 +, 단항 -
//   - 괄호: (, )
//   - 허용 함수: TODAY(), NOW(), DATE(y, m, d)
//   - 집계 함수: SUM, AVERAGE, MIN, MAX, COUNT
//       인수는 같은 시트 범위(E4:E24), 셀 참조, 사칙연산식만 허용.
//       범위/참조 안의 빈칸·글자·논리값은 엑셀과 같이 무시하고 숫자·날짜만 집계한다.
//       오류 값이나 계산할 수 없는 수식이 범위에 있으면 전체를 계산하지 않는다.
//   - 계산 결과가 없는(또는 TODAY/NOW를 쓰는) 참조 수식은 같은 계산기로 재귀 계산(깊이 제한)
// 그 외의 함수(ROUND, IF, SUMIF, COUNTA 등), 연산자(^, %, &, <, > 등), 문자열, 타 시트 참조(!)가
// 하나라도 존재하면 절대로 계산하지 않고 success: false를 반환합니다.
// =============================================================================

type TokenType = '+' | '-' | '*' | '/' | '(' | ')' | ',' | 'NUMBER' | 'STRING' | 'TODAY' | 'NOW' | 'CELL_REF' | 'RANGE' | 'FUNC';

const AGGREGATE_FUNCS = ['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT'] as const;
const CONDITIONAL_FUNCS = ['SUMIF', 'COUNTIF', 'AVERAGEIF'] as const;

const isBlankValue = (v: any) => v === undefined || v === null || v === '';

/**
 * SUMIF/COUNTIF/AVERAGEIF 조건 비교 (엑셀 규칙의 안전한 부분집합)
 * - "KACF": 대소문자 무시 같음, 와일드카드 * ? 지원 (~* ~? 는 문자 그대로)
 * - ">0", "<=100", "<>0", "=5": 숫자 비교
 * - "<>": 빈칸이 아닌 칸, "" 또는 "=": 빈칸
 * 지원하지 않는 조건(문자 크기 비교 "<abc", 날짜 문자열 비교 등)은 예외 → 계산 포기
 */
function buildCriteriaMatcher(criteria: any): (cellVal: any) => boolean {
  if (typeof criteria === 'number') {
    return (v) => aggregateValue(v) === criteria;
  }
  if (typeof criteria !== 'string') {
    throw new Error('Unsupported criteria');
  }
  const m = criteria.match(/^(<=|>=|<>|=|<|>)?([\s\S]*)$/)!;
  const op = m[1] || '=';
  const operand = m[2];

  if (operand === '') {
    if (op === '=') return (v) => isBlankValue(v);
    if (op === '<>') return (v) => !isBlankValue(v);
    throw new Error('Unsupported empty criteria');
  }

  const num = Number(operand.replace(/,/g, ''));
  if (operand.trim() !== '' && isFinite(num)) {
    return (v) => {
      const n = aggregateValue(v);
      if (op === '<>') return n === null ? true : n !== num;
      if (n === null) {
        // 숫자처럼 생긴 글자("100")는 같음 비교에서만 인정
        return op === '=' && typeof v === 'string' && v.trim() === operand.trim();
      }
      switch (op) {
        case '=': return n === num;
        case '<': return n < num;
        case '>': return n > num;
        case '<=': return n <= num;
        case '>=': return n >= num;
        default: return false;
      }
    };
  }

  if (op !== '=' && op !== '<>') {
    throw new Error('Unsupported text comparison criteria');
  }
  let pattern = '';
  for (let i = 0; i < operand.length; i++) {
    const ch = operand[i];
    if (ch === '~' && (operand[i + 1] === '*' || operand[i + 1] === '?' || operand[i + 1] === '~')) {
      pattern += '\\' + operand[i + 1];
      i++;
    } else if (ch === '*') {
      pattern += '[\\s\\S]*';
    } else if (ch === '?') {
      pattern += '[\\s\\S]';
    } else {
      pattern += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
  }
  const re = new RegExp(`^${pattern}$`, 'i');
  const textOf = (v: any) => (isBlankValue(v) ? '' : v instanceof Date ? '' : String(v));
  return op === '='
    ? (v) => typeof v === 'string' && re.test(textOf(v))
    : (v) => !(typeof v === 'string' && re.test(textOf(v)));
}
const MAX_FORMULA_DEPTH = 16;
const MAX_RANGE_CELLS = 100000;

function splitCellRef(ref: string): { col: number; row: number } {
  const m = ref.match(/^([A-Z]{1,3})(\d{1,7})$/);
  if (!m) throw new Error(`Invalid cell ref ${ref}`);
  let col = 0;
  for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { col: col - 1, row: parseInt(m[2], 10) };
}

// 범위/참조 집계용 값 변환: 숫자·날짜만 숫자로, 빈칸·글자·논리값은 null(무시)
function aggregateValue(raw: any): number | null {
  if (raw instanceof Date) return excelSerialFromDate(raw);
  if (typeof raw === 'number' && isFinite(raw)) return raw;
  return null;
}

interface Token {
  type: TokenType;
  value: any;
}

class FormulaTokenizer {
  private input: string;
  private pos = 0;

  constructor(input: string) {
    let raw = input.trim();
    if (raw.startsWith('=')) {
      raw = raw.slice(1).trim();
    }
    this.input = raw;
  }

  tokenize(): Token[] | null {
    const tokens: Token[] = [];
    const len = this.input.length;

    while (this.pos < len) {
      const ch = this.input[this.pos];

      // 공백 무시
      if (/\s/.test(ch)) {
        this.pos++;
        continue;
      }

      // 사칙연산자, 괄호, 쉼표(집계 함수 인수 구분 전용 - 파서가 함수 밖 쉼표는 거부)
      if (ch === '+' || ch === '-' || ch === '*' || ch === '/' || ch === '(' || ch === ')' || ch === ',') {
        tokens.push({ type: ch, value: ch });
        this.pos++;
        continue;
      }

      // 숫자 리터럴
      if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(this.input[this.pos + 1] || ''))) {
        let numStr = '';
        while (this.pos < len && /[0-9.]/.test(this.input[this.pos])) {
          numStr += this.input[this.pos];
          this.pos++;
        }
        const num = Number(numStr);
        if (isNaN(num)) return null;
        tokens.push({ type: 'NUMBER', value: num });
        continue;
      }

      const remaining = this.input.slice(this.pos);

      // TODAY()
      if (remaining.toUpperCase().startsWith('TODAY()')) {
        tokens.push({ type: 'TODAY', value: 'TODAY' });
        this.pos += 7;
        continue;
      }

      // NOW()
      if (remaining.toUpperCase().startsWith('NOW()')) {
        tokens.push({ type: 'NOW', value: 'NOW' });
        this.pos += 5;
        continue;
      }

      // DATE(y, m, d)
      const dateMatch = remaining.match(/^DATE\s*\(\s*(\d{4})\s*,\s*(\d{1,2})\s*,\s*(\d{1,2})\s*\)/i);
      if (dateMatch) {
        const y = parseInt(dateMatch[1], 10);
        const m = parseInt(dateMatch[2], 10);
        const d = parseInt(dateMatch[3], 10);
        const dt = new Date(y, m - 1, d);
        tokens.push({ type: 'NUMBER', value: excelSerialFromDate(dt) });
        this.pos += dateMatch[0].length;
        continue;
      }

      // 문자열 리터럴 ("" 는 큰따옴표 하나). 파서는 SUMIF/COUNTIF/AVERAGEIF의 조건 인수에서만 허용한다.
      if (ch === '"') {
        let s = '';
        this.pos++;
        let closed = false;
        while (this.pos < len) {
          const c = this.input[this.pos];
          if (c === '"') {
            if (this.input[this.pos + 1] === '"') {
              s += '"';
              this.pos += 2;
              continue;
            }
            closed = true;
            this.pos++;
            break;
          }
          s += c;
          this.pos++;
        }
        if (!closed) return null;
        tokens.push({ type: 'STRING', value: s });
        continue;
      }

      // 집계/조건 함수 (SUMIFS, COUNTA, MAXA 등 비슷한 이름은 바로 뒤가 '('가 아니라서 거부됨)
      const funcMatch = remaining.match(/^(SUMIF|COUNTIF|AVERAGEIF|SUM|AVERAGE|MIN|MAX|COUNT)\s*\(/i);
      if (funcMatch) {
        tokens.push({ type: 'FUNC', value: funcMatch[1].toUpperCase() });
        tokens.push({ type: '(', value: '(' });
        this.pos += funcMatch[0].length;
        continue;
      }

      // 셀 참조: $?열문자$?행번호 (동일 시트만). 바로 뒤에 :셀참조가 오면 범위(RANGE)
      const cellRefMatch = remaining.match(/^(\$?[A-Za-z]{1,3}\$?[0-9]{1,7})\b/);
      if (cellRefMatch) {
        const fullMatched = cellRefMatch[1];
        const rawAfter = remaining.slice(fullMatched.length);
        const afterRef = rawAfter.trimStart();
        // 다른 시트 참조(Sheet1!) 또는 함수 호출(LOG10(x))인 경우 거부
        if (afterRef.startsWith('!') || afterRef.startsWith('(')) {
          return null;
        }
        if (rawAfter.startsWith(':')) {
          const secondMatch = rawAfter.slice(1).match(/^(\$?[A-Za-z]{1,3}\$?[0-9]{1,7})\b/);
          if (!secondMatch) return null;
          const after2 = rawAfter.slice(1 + secondMatch[1].length).trimStart();
          if (after2.startsWith('!') || after2.startsWith('(') || after2.startsWith(':')) {
            return null;
          }
          tokens.push({
            type: 'RANGE',
            value: {
              start: fullMatched.replace(/\$/g, '').toUpperCase(),
              end: secondMatch[1].replace(/\$/g, '').toUpperCase(),
            },
          });
          this.pos += fullMatched.length + 1 + secondMatch[1].length;
          continue;
        }
        if (afterRef.startsWith(':')) {
          return null;
        }
        const cleanRef = fullMatched.replace(/\$/g, '').toUpperCase();
        tokens.push({ type: 'CELL_REF', value: cleanRef });
        this.pos += fullMatched.length;
        continue;
      }

      // 화이트리스트 외의 문자(함수명, ^, %, &, 문자열, 쉼표, 비교연산자 등)는 즉시 거부
      return null;
    }

    return tokens;
  }
}

class FormulaParser {
  private tokens: Token[];
  private resolveCell: (ref: string) => any;
  private depth: number;
  private pos = 0;

  constructor(tokens: Token[], resolveCell: (ref: string) => any, depth = 0) {
    this.tokens = tokens;
    this.resolveCell = resolveCell;
    this.depth = depth;
  }

  /**
   * 참조 셀의 실제 값을 구한다.
   * - 수식 셀: 계산 결과가 없거나 TODAY/NOW를 쓰면 같은 계산기로 재귀 계산,
   *   실패하면 저장된 계산 결과를 쓰고, 그것도 없으면 예외(전체 계산 포기)
   * - 오류 값: 예외
   * - 서식 있는 텍스트/하이퍼링크: 글자로 취급
   */
  private resolveRaw(ref: string): any {
    const raw = this.resolveCell(ref);
    if (!raw || typeof raw !== 'object' || raw instanceof Date) return raw;

    if (typeof (raw as any).formula === 'string') {
      const formulaStr = (raw as any).formula as string;
      const cached = (raw as any).result;
      const hasCached = cached !== undefined && cached !== null && !(typeof cached === 'object' && 'error' in cached);
      const isVolatile = /TODAY\s*\(|NOW\s*\(/i.test(formulaStr);
      if (!hasCached || isVolatile) {
        if (this.depth < MAX_FORMULA_DEPTH) {
          const sub = evaluateFormula(formulaStr, this.resolveCell, this.depth + 1);
          if (sub.success) return sub.result;
        }
        if (hasCached) return cached;
        throw new Error(`Cannot evaluate dependent formula at ${ref}`);
      }
      return cached;
    }
    if ('result' in raw) {
      const cached = (raw as any).result;
      if (cached === undefined || cached === null || (typeof cached === 'object')) {
        throw new Error(`Unresolved cell object at ${ref}`);
      }
      return cached;
    }
    if ('error' in raw) throw new Error(`Error value at ${ref}`);
    if ('richText' in raw && Array.isArray((raw as any).richText)) {
      return (raw as any).richText.map((t: any) => t?.text || '').join('');
    }
    if ('text' in raw) return String((raw as any).text ?? '');
    throw new Error(`Unsupported cell object at ${ref}`);
  }

  private collectRange(startRef: string, endRef: string): number[] {
    const a = splitCellRef(startRef);
    const b = splitCellRef(endRef);
    const r1 = Math.min(a.row, b.row);
    const r2 = Math.max(a.row, b.row);
    const c1 = Math.min(a.col, b.col);
    const c2 = Math.max(a.col, b.col);
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_RANGE_CELLS) {
      throw new Error('Range too large');
    }
    const nums: number[] = [];
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const n = aggregateValue(this.resolveRaw(`${getColumnLabel(c)}${r}`));
        if (n !== null) nums.push(n);
      }
    }
    return nums;
  }

  /** 범위 또는 단일 셀 인수를 행 우선 셀 주소 목록으로 펼친다 (크기도 함께 반환) */
  private consumeRefArg(): { refs: string[]; rows: number; cols: number; startRow: number; startCol: number } {
    const t = this.peek();
    let startRef: string;
    let endRef: string;
    if (t?.type === 'RANGE') {
      this.consume('RANGE');
      startRef = t.value.start;
      endRef = t.value.end;
    } else if (t?.type === 'CELL_REF') {
      this.consume('CELL_REF');
      startRef = endRef = t.value;
    } else {
      throw new Error('Range argument expected');
    }
    const a = splitCellRef(startRef);
    const b = splitCellRef(endRef);
    const r1 = Math.min(a.row, b.row);
    const r2 = Math.max(a.row, b.row);
    const c1 = Math.min(a.col, b.col);
    const c2 = Math.max(a.col, b.col);
    const rows = r2 - r1 + 1;
    const cols = c2 - c1 + 1;
    if (rows * cols > MAX_RANGE_CELLS) throw new Error('Range too large');
    const refs: string[] = [];
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) refs.push(`${getColumnLabel(c)}${r}`);
    }
    return { refs, rows, cols, startRow: r1, startCol: c1 };
  }

  /** SUMIF(조건범위, 조건, [합계범위]) / COUNTIF(조건범위, 조건) / AVERAGEIF(조건범위, 조건, [평균범위]) */
  private parseConditional(): number {
    const name = this.consume('FUNC').value as (typeof CONDITIONAL_FUNCS)[number];
    this.consume('(');
    const critRange = this.consumeRefArg();
    this.consume(',');

    // 조건: 문자열, 숫자(단항 -), 또는 셀 참조의 값
    let criteria: any;
    const ct = this.peek();
    if (ct?.type === 'STRING') {
      criteria = this.consume('STRING').value;
    } else if (ct?.type === 'NUMBER') {
      criteria = this.consume('NUMBER').value;
    } else if (ct?.type === '-' && this.tokens[this.pos + 1]?.type === 'NUMBER') {
      this.consume('-');
      criteria = -this.consume('NUMBER').value;
    } else if (ct?.type === 'CELL_REF') {
      const v = this.resolveRaw(this.consume('CELL_REF').value);
      if (isBlankValue(v)) throw new Error('Blank criteria cell');
      criteria = v instanceof Date ? excelSerialFromDate(v) : v;
    } else {
      throw new Error('Unsupported criteria argument');
    }
    const matches = buildCriteriaMatcher(criteria);

    let valueRefs: string[] | null = null;
    if (name !== 'COUNTIF' && this.peek()?.type === ',') {
      this.consume(',');
      const sumArg = this.consumeRefArg();
      // 엑셀 규칙: 합계 범위는 왼쪽 위 칸을 기준으로 조건 범위와 같은 크기로 맞춘다
      valueRefs = [];
      for (let r = 0; r < critRange.rows; r++) {
        for (let c = 0; c < critRange.cols; c++) {
          valueRefs.push(`${getColumnLabel(sumArg.startCol + c)}${sumArg.startRow + r}`);
        }
      }
    }
    this.consume(')');

    let count = 0;
    let sum = 0;
    let numericCount = 0;
    critRange.refs.forEach((ref, idx) => {
      const cv = this.resolveRaw(ref);
      if (!matches(cv)) return;
      count++;
      const target = valueRefs ? this.resolveRaw(valueRefs[idx]) : cv;
      const n = aggregateValue(target);
      if (n !== null) {
        sum += n;
        numericCount++;
      }
    });

    if (name === 'COUNTIF') return count;
    if (name === 'SUMIF') return sum;
    if (numericCount === 0) throw new Error('#DIV/0!');
    return sum / numericCount;
  }

  private parseAggregate(): number {
    const name = this.consume('FUNC').value as (typeof AGGREGATE_FUNCS)[number];
    this.consume('(');
    if (this.peek()?.type === ')') {
      throw new Error('Empty argument list');
    }
    const nums: number[] = [];
    while (true) {
      const t = this.peek();
      if (!t) throw new Error('Unexpected end of tokens');
      const next = this.tokens[this.pos + 1];
      const isArgEnd = next?.type === ',' || next?.type === ')';
      if (t.type === 'RANGE' && isArgEnd) {
        this.consume('RANGE');
        nums.push(...this.collectRange(t.value.start, t.value.end));
      } else if (t.type === 'CELL_REF' && isArgEnd) {
        // 단독 셀 참조 인수는 범위와 같이 취급 (빈칸·글자 무시)
        this.consume('CELL_REF');
        const n = aggregateValue(this.resolveRaw(t.value));
        if (n !== null) nums.push(n);
      } else {
        // 직접 계산식 인수 (예: SUM(A1*2, 10))
        nums.push(this.parseExpr());
      }
      if (this.peek()?.type === ',') {
        this.consume(',');
        continue;
      }
      this.consume(')');
      break;
    }

    let sum = 0;
    for (const n of nums) sum += n;
    switch (name) {
      case 'SUM':
        return sum;
      case 'AVERAGE':
        if (nums.length === 0) throw new Error('#DIV/0!');
        return sum / nums.length;
      case 'MIN': {
        if (nums.length === 0) return 0;
        let m = nums[0];
        for (const n of nums) if (n < m) m = n;
        return m;
      }
      case 'MAX': {
        if (nums.length === 0) return 0;
        let m = nums[0];
        for (const n of nums) if (n > m) m = n;
        return m;
      }
      case 'COUNT':
        return nums.length;
      default:
        throw new Error(`Unsupported function ${name}`);
    }
  }

  private peek(): Token | null {
    return this.tokens[this.pos] || null;
  }

  private consume(expectedType?: TokenType): Token {
    const token = this.peek();
    if (!token || (expectedType && token.type !== expectedType)) {
      throw new Error(`Unexpected token: ${JSON.stringify(token)}`);
    }
    this.pos++;
    return token;
  }

  parse(): number {
    const val = this.parseExpr();
    if (this.pos < this.tokens.length) {
      throw new Error(`Trailing tokens`);
    }
    return val;
  }

  private parseExpr(): number {
    let left = this.parseTerm();
    while (this.peek() && (this.peek()!.type === '+' || this.peek()!.type === '-')) {
      const op = this.consume().type;
      const right = this.parseTerm();
      if (op === '+') left = left + right;
      else left = left - right;
    }
    return left;
  }

  private parseTerm(): number {
    let left = this.parseFactor();
    while (this.peek() && (this.peek()!.type === '*' || this.peek()!.type === '/')) {
      const op = this.consume().type;
      const right = this.parseFactor();
      if (op === '*') left = left * right;
      else {
        if (right === 0) throw new Error('Division by zero');
        left = left / right;
      }
    }
    return left;
  }

  private parseFactor(): number {
    const token = this.peek();
    if (!token) throw new Error('Unexpected end of tokens');

    // 단항 연산자 (+, -)
    if (token.type === '+') {
      this.consume('+');
      return +this.parseFactor();
    }
    if (token.type === '-') {
      this.consume('-');
      return -this.parseFactor();
    }

    if (token.type === 'NUMBER') {
      return this.consume('NUMBER').value;
    }

    if (token.type === 'TODAY' || token.type === 'NOW') {
      const isNow = token.type === 'NOW';
      this.consume();
      const now = new Date();
      const day = excelSerialFromDate(new Date(now.getFullYear(), now.getMonth(), now.getDate()));
      if (!isNow) return day;
      // NOW()는 날짜 + 하루 중 지난 비율(시각)까지 (K3)
      const secs = now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds();
      return day + secs / 86400;
    }

    if (token.type === 'FUNC') {
      if ((CONDITIONAL_FUNCS as readonly string[]).includes(token.value)) {
        return this.parseConditional();
      }
      return this.parseAggregate();
    }

    if (token.type === 'CELL_REF') {
      const ref = this.consume('CELL_REF').value;
      const rawVal = this.resolveRaw(ref);
      // 엑셀과 같이 사칙연산에서 빈칸은 0, 논리값은 1/0
      if (isBlankValue(rawVal)) return 0;
      if (typeof rawVal === 'boolean') return rawVal ? 1 : 0;
      const parsed = parseDateOrNumber(rawVal);
      if (parsed === null) {
        throw new Error(`Cannot parse cell reference ${ref} to numeric date/value`);
      }
      return parsed;
    }

    if (token.type === '(') {
      this.consume('(');
      const val = this.parseExpr();
      this.consume(')');
      return val;
    }

    throw new Error(`Unexpected token: ${JSON.stringify(token)}`);
  }
}

/**
 * 화이트리스트 기반 안전한 뷰어 수식 계산기
 * 화이트리스트에 부합하지 않는 함수나 연산자는 틀린 숫자를 만들지 않고 즉시 success: false 반환
 */
export function evaluateFormula(
  formula: string,
  resolveCell: (ref: string) => any,
  depth = 0
): { success: boolean; result?: any; formulaText: string } {
  const formulaText = formula.startsWith('=') ? formula : `=${formula}`;
  if (!formula || typeof formula !== 'string') {
    return { success: false, formulaText: '' };
  }

  try {
    const tokenizer = new FormulaTokenizer(formula);
    const tokens = tokenizer.tokenize();
    if (!tokens || tokens.length === 0) {
      return { success: false, formulaText };
    }

    const parser = new FormulaParser(tokens, resolveCell, depth);
    const result = parser.parse();
    if (typeof result === 'number' && !isNaN(result) && isFinite(result)) {
      // 엑셀과 같이 유효숫자 15자리로 정리 (0.1+0.2 = 0.30000000000000004 방지)
      return { success: true, result: parseFloat(result.toPrecision(15)), formulaText };
    }
    return { success: false, formulaText };
  } catch {
    return { success: false, formulaText };
  }
}

/**
 * XLSX, XLS, CSV Data URL 또는 Base64 문자열을 워크북 객체로 파싱합니다 (동기 파서).
 */
export function parseExcelWorkbook(dataOrUrl: string, cacheKey?: string): ParsedWorkbook {
  const dataSignature = cacheKey
    ? `${cacheKey}_${(dataOrUrl || '').slice(0, 100)}_${(dataOrUrl || '').length}_${(dataOrUrl || '').slice(-100)}`
    : undefined;

  if (dataSignature && excelCache.has(dataSignature)) {
    return excelCache.get(dataSignature)!;
  }

  try {
    const bytes = dataUrlToUint8Array(dataOrUrl);
    // cellStyles: 숨긴 행·열(!rows/!cols hidden)을 읽기 위해 필요
    const workbook = XLSX.read(bytes, { type: 'array', cellDates: true, cellStyles: true, dateNF: 'yyyy-mm-dd' });

    const sheets: Record<string, (string | number)[][]> = {};
    const cellStyles: Record<string, CellVisualInfo[][]> = {};
    const merges: Record<string, CellMergeRange[]> = {};
    const hiddenRows: Record<string, number[]> = {};
    const hiddenCols: Record<string, number[]> = {};
    const sheetNames = workbook.SheetNames || [];

    sheetNames.forEach((name) => {
      const sheet = workbook.Sheets[name];
      if (sheet && sheet['!ref']) {
        const range = XLSX.utils.decode_range(sheet['!ref']);
        hiddenRows[name] = (sheet['!rows'] || [])
          .map((ri: any, R: number) => (ri && ri.hidden && R >= range.s.r ? R - range.s.r : -1))
          .filter((i: number) => i >= 0);
        hiddenCols[name] = (sheet['!cols'] || [])
          .map((ci: any, C: number) => (ci && ci.hidden && C >= range.s.c ? C - range.s.c : -1))
          .filter((i: number) => i >= 0);
        const rows: (string | number)[][] = [];
        const sheetStylesList: CellVisualInfo[][] = [];

        for (let R = range.s.r; R <= range.e.r; ++R) {
          const rowVals: (string | number)[] = [];
          const rowStyles: CellVisualInfo[] = [];

          for (let C = range.s.c; C <= range.e.c; ++C) {
            const addr = XLSX.utils.encode_cell({ r: R, c: C });
            const cell = sheet[addr];
            let cellText = '';
            let rawType: 'number' | 'date' | 'boolean' | 'error' | 'string' = 'string';

            if (cell) {
              if (cell.t === 'n') rawType = 'number';
              else if (cell.t === 'd') rawType = 'date';
              else if (cell.t === 'b') rawType = 'boolean';
              else if (cell.t === 'e') rawType = 'error';

              if (cell.w !== undefined && cell.w !== null) {
                cellText = cell.w;
              } else if (cell.t === 'd' && cell.v instanceof Date) {
                cellText = formatCellValue(cell.v, cell.z);
              } else if (cell.v !== undefined && cell.v !== null) {
                cellText = formatCellValue(cell.v, cell.z);
              }
            }

            let defaultAlign: 'left' | 'center' | 'right' = 'left';
            if (rawType === 'number' || rawType === 'date') defaultAlign = 'right';
            else if (rawType === 'boolean' || rawType === 'error') defaultAlign = 'center';

            rowVals.push(cellText);
            rowStyles.push({
              value: cellText,
              formattedText: cellText,
              rawType,
              align: defaultAlign,
            });
          }
          rows.push(rowVals);
          sheetStylesList.push(rowStyles);
        }
        sheets[name] = rows;
        cellStyles[name] = sheetStylesList;

        const rawMerges = sheet['!merges'];
        if (Array.isArray(rawMerges) && rawMerges.length > 0) {
          merges[name] = rawMerges
            .filter((m) => m && m.s && m.e)
            .map((m) => ({
              s: { r: m.s.r, c: m.s.c },
              e: { r: m.e.r, c: m.e.c },
            }));
        } else {
          merges[name] = [];
        }
      } else {
        sheets[name] = [];
        cellStyles[name] = [];
        merges[name] = [];
      }
    });

    const result: ParsedWorkbook = {
      sheetNames: sheetNames.length > 0 ? sheetNames : ['Sheet1'],
      sheets: Object.keys(sheets).length > 0 ? sheets : { Sheet1: [] },
      cellStyles,
      merges,
      hasDetailedStyles: false,
      hiddenRows,
      hiddenCols,
    };

    if (dataSignature) {
      excelCache.set(dataSignature, result);
    }

    return result;
  } catch (err) {
    console.error('엑셀/CSV 파싱 오류:', err);
    return {
      sheetNames: ['Sheet1'],
      sheets: { Sheet1: [['(파일을 읽을 수 없습니다)']] },
    };
  }
}

export function generateExcelDataUrl(
  sheets: Record<string, (string | number)[][]>,
  format: 'xlsx' | 'csv' = 'xlsx'
): string {
  const workbook = XLSX.utils.book_new();

  const sheetNames = Object.keys(sheets);
  if (sheetNames.length === 0) {
    const ws = XLSX.utils.aoa_to_sheet([['']]);
    XLSX.utils.book_append_sheet(workbook, ws, 'Sheet1');
  } else {
    sheetNames.forEach((name) => {
      const rows = sheets[name] || [];
      const ws = XLSX.utils.aoa_to_sheet(rows);
      XLSX.utils.book_append_sheet(workbook, ws, name.slice(0, 31));
    });
  }

  if (format === 'csv') {
    const firstSheetName = workbook.SheetNames[0] || 'Sheet1';
    const csvStr = XLSX.utils.sheet_to_csv(workbook.Sheets[firstSheetName]);
    const b64 = btoa(unescape(encodeURIComponent(csvStr)));
    return `data:text/csv;charset=utf-8;base64,${b64}`;
  }

  const base64Out = XLSX.write(workbook, { bookType: 'xlsx', type: 'base64' });
  return `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${base64Out}`;
}

export function sheetRowsToMarkdownTable(rows: (string | number)[][]): string {
  if (!rows || rows.length === 0) return '';

  let maxCols = 0;
  rows.forEach((r) => {
    maxCols = Math.max(maxCols, r.length);
  });
  if (maxCols === 0) return '';

  const headerRow = rows[0] || [];
  const headerCols: string[] = [];
  for (let c = 0; c < maxCols; c++) {
    const val = String(headerRow[c] ?? '').trim();
    headerCols.push(val || `열 ${c + 1}`);
  }

  const lines: string[] = [];
  lines.push(`| ${headerCols.join(' | ')} |`);
  lines.push(`| ${headerCols.map(() => '---').join(' | ')} |`);

  for (let r = 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const cols: string[] = [];
    for (let c = 0; c < maxCols; c++) {
      const val = String(row[c] ?? '').replace(/\|/g, '\\|').replace(/\n/g, ' ').trim();
      cols.push(val);
    }
    lines.push(`| ${cols.join(' | ')} |`);
  }

  return lines.join('\n');
}

export function getColumnLabel(index: number): string {
  let label = '';
  let num = index;
  while (num >= 0) {
    label = String.fromCharCode((num % 26) + 65) + label;
    num = Math.floor(num / 26) - 1;
  }
  return label;
}

function parseArgbColor(colorObj: any): string | undefined {
  if (!colorObj) return undefined;
  if (typeof colorObj === 'string') {
    if (colorObj.startsWith('#')) return colorObj;
    if (colorObj.length === 8) return `#${colorObj.slice(2)}`;
    return `#${colorObj}`;
  }
  if (colorObj.argb && typeof colorObj.argb === 'string') {
    const argb = colorObj.argb;
    if (argb.length === 8) {
      return `#${argb.slice(2)}`;
    }
    return `#${argb}`;
  }
  return undefined;
}

/**
 * ExcelJS를 사용하여 원본 셀 서식(글자색, 채우기색, 굵게, 정렬, 테두리, numFmt, richText, 수식)을 포함해 워크북을 정밀 파싱합니다.
 */
export async function parseExcelWorkbookWithStyles(dataOrUrl: string, cacheKey?: string): Promise<ParsedWorkbook> {
  const dataSignature = cacheKey
    ? `${cacheKey}_${(dataOrUrl || '').slice(0, 100)}_${(dataOrUrl || '').length}_${(dataOrUrl || '').slice(-100)}`
    : undefined;

  if (dataSignature && excelCache.has(dataSignature)) {
    const cached = excelCache.get(dataSignature)!;
    if (cached.hasDetailedStyles) {
      return cached;
    }
  }

  try {
    const rawBytes = await getBytesFromDataOrUrl(dataOrUrl);
    const isCsv = (dataOrUrl || '').startsWith('data:text/csv') || (dataOrUrl || '').includes('csv;base64');
    if (isCsv) {
      return parseExcelWorkbook(dataOrUrl, cacheKey);
    }

    const bytes = await normalizeHancellXlsx(rawBytes);
    const wb = new ExcelJS.Workbook();
    const arrayBuf = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    await wb.xlsx.load(arrayBuf as any);

    const sheetNames: string[] = [];
    const sheets: Record<string, (string | number)[][]> = {};
    const merges: Record<string, CellMergeRange[]> = {};
    const cellStyles: Record<string, CellVisualInfo[][]> = {};
    const colWidths: Record<string, (number | undefined)[]> = {};
    const rowHeights: Record<string, (number | undefined)[]> = {};
    const hiddenRows: Record<string, number[]> = {};
    const hiddenCols: Record<string, number[]> = {};
    const layouts: Record<string, SheetLayout> = {};
    const printSetups: Record<string, SheetPrintSetup> = {};
    const mdw = await readDigitWidth(bytes);

    wb.worksheets.forEach((ws: any) => {
      const sName = ws.name || 'Sheet1';
      sheetNames.push(sName);

      const rows: (string | number)[][] = [];
      const sheetStyles: CellVisualInfo[][] = [];
      const metrics = sheetMetrics(ws, mdw);
      printSetups[sName] = {
        ...ws.pageSetup,
        rowBreaks: (ws.rowBreaks || []).map((b: any) => Number(b.id)).filter((n: number) => n > 0),
        header: ws.headerFooter?.oddHeader || undefined,
        footer: ws.headerFooter?.oddFooter || undefined,
      };
      const images = readSheetImages(wb, ws, metrics);
      layouts[sName] = {
        defaultColPx: metrics.defaultColPx,
        defaultRowPx: metrics.defaultRowPx,
        showGridLines: ws.views?.[0]?.showGridLines !== false,
        images,
      };
      // 내용 아래·오른쪽에 놓인 그림까지 보이도록 범위를 넓힌다
      const rowCount = Math.max(ws.rowCount || 0, ...images.map((im) => im.to.row + 1));
      const colCount = Math.max(ws.columnCount || 0, ...images.map((im) => im.to.column + 1));

      // 열 너비(엑셀 문자 단위 → px)와 행 높이(pt → px)
      const cw: (number | undefined)[] = [];
      for (let c = 1; c <= colCount; c++) {
        const w = ws.getColumn(c)?.width;
        cw.push(typeof w === 'number' && w > 0 ? colWidthToPx(w, mdw) : undefined);
      }
      colWidths[sName] = cw;
      const rh: (number | undefined)[] = [];
      for (let r = 1; r <= rowCount; r++) {
        const h = ws.getRow(r)?.height;
        rh.push(typeof h === 'number' && h > 0 ? rowHeightToPx(h) : undefined);
      }
      rowHeights[sName] = rh;
      const hc: number[] = [];
      for (let c = 1; c <= colCount; c++) if (ws.getColumn(c)?.hidden) hc.push(c - 1);
      hiddenCols[sName] = hc;
      const hr: number[] = [];
      for (let r = 1; r <= rowCount; r++) if (ws.getRow(r)?.hidden) hr.push(r - 1);
      hiddenRows[sName] = hr;

      // 셀 참조 맵 (수식 평가용)
      const cellValMap = new Map<string, any>();
      for (let r = 1; r <= rowCount; r++) {
        const row = ws.getRow(r);
        for (let c = 1; c <= colCount; c++) {
          const cell = row.getCell(c);
          const ref = `${getColumnLabel(c - 1)}${r}`;
          // 수식 셀은 { formula, result } 객체 그대로 보관한다.
          // 계산기가 계산 결과 없음/TODAY 사용 여부를 보고 재귀 계산할지 저장값을 쓸지 정한다.
          cellValMap.set(ref, cell.value);
        }
      }

      for (let r = 1; r <= rowCount; r++) {
        const row = ws.getRow(r);
        const rowVals: (string | number)[] = [];
        const rowStyles: CellVisualInfo[] = [];

        for (let c = 1; c <= colCount; c++) {
          const cell = row.getCell(c);
          const numFmt = localizeNumFmt(cell.numFmt);
          let rawVal = cell.value;
          let val: any = rawVal;
          let formattedText = '';
          let richTextRuns: RichTextRun[] | undefined = undefined;
          let isFormulaFallback = false;
          let rawType: 'number' | 'date' | 'boolean' | 'error' | 'string' = 'string';

          if (rawVal && typeof rawVal === 'object') {
            // 1. 수식(formula) 객체 처리
            if ('formula' in rawVal) {
              // ExcelJS는 계산 결과가 0이나 빈 글이면 value에서 빼 버린다. 셀에 남은 저장값을 되살려 수식 글자가 그대로 보이지 않게 한다
              if (rawVal.result === undefined && cell.result !== undefined) rawVal = { ...rawVal, result: cell.result };
              const formulaStr = String(rawVal.formula || '');
              const hasVolatile = formulaStr.includes('TODAY') || formulaStr.includes('NOW');
              const hasCachedResult = rawVal.result !== undefined && rawVal.result !== null;

              if (!hasCachedResult || hasVolatile) {
                const evalResult = evaluateFormula(formulaStr, (ref) => cellValMap.get(ref));
                if (evalResult.success) {
                  val = evalResult.result;
                  formattedText = formatCellValue(val, numFmt);
                  if (typeof val === 'number') rawType = 'number';
                  else if (val instanceof Date) rawType = 'date';
                } else if (hasCachedResult) {
                  val = rawVal.result;
                  formattedText = formatCellValue(val, numFmt);
                  if (typeof val === 'number') rawType = 'number';
                  else if (val instanceof Date) rawType = 'date';
                  else if (typeof val === 'boolean') rawType = 'boolean';
                } else {
                  val = evalResult.formulaText;
                  formattedText = evalResult.formulaText;
                  isFormulaFallback = true;
                  rawType = 'string';
                }
              } else {
                val = rawVal.result;
                formattedText = formatCellValue(val, numFmt);
                if (typeof val === 'number') rawType = 'number';
                else if (val instanceof Date) rawType = 'date';
                else if (typeof val === 'boolean') rawType = 'boolean';
              }
            } else if ('richText' in rawVal && Array.isArray(rawVal.richText)) {
              // 2. RichText 처리
              const runs: RichTextRun[] = rawVal.richText.map((item: any) => ({
                text: item.text || '',
                color: parseArgbColor(item.font?.color),
                bold: !!item.font?.bold,
                italic: !!item.font?.italic,
                size: item.font?.size,
              }));
              richTextRuns = runs;
              val = runs.map((t) => t.text).join('');
              formattedText = val;
              rawType = 'string';
            } else if ('text' in rawVal) {
              val = rawVal.text;
              formattedText = formatCellValue(val, numFmt);
              rawType = 'string';
            } else if (rawVal instanceof Date) {
              val = rawVal;
              formattedText = formatCellValue(val, numFmt);
              rawType = 'date';
            } else if ('error' in rawVal) {
              val = rawVal.error;
              formattedText = String(val);
              rawType = 'error';
            } else {
              val = String(rawVal);
              formattedText = formatCellValue(val, numFmt);
              rawType = 'string';
            }
          } else {
            if (typeof rawVal === 'number') rawType = 'number';
            else if (typeof rawVal === 'boolean') rawType = 'boolean';
            formattedText = formatCellValue(val, numFmt);
          }

          if (val === undefined || val === null) val = '';
          rowVals.push(formattedText || String(val));

          const font = cell.font || {};
          const fill = cell.fill || {};
          const alignment = cell.alignment || {};
          const border = cell.border || {};

          let textColor = parseArgbColor(font.color);
          let bgColor: string | undefined = undefined;
          if (fill.type === 'pattern' && fill.fgColor) {
            bgColor = parseArgbColor(fill.fgColor);
          }

          // 가로 정렬: 원본 지정이 없으면 엑셀 기본 정렬 (숫자·날짜: right, 문자: left, 논리·오류: center)
          let align: 'left' | 'center' | 'right';
          if (alignment.horizontal === 'center' || alignment.horizontal === 'right' || alignment.horizontal === 'left') {
            align = alignment.horizontal;
          } else {
            if (rawType === 'number' || rawType === 'date') {
              align = 'right';
            } else if (rawType === 'boolean' || rawType === 'error') {
              align = 'center';
            } else {
              align = 'left';
            }
          }

          const hasBorder = !!(border.top?.style || border.bottom?.style || border.left?.style || border.right?.style);
          const borderColor = parseArgbColor(border.top?.color || border.bottom?.color || border.left?.color || border.right?.color);
          const sides: NonNullable<CellVisualInfo['border']>['sides'] = {};
          for (const side of ['top', 'bottom', 'left', 'right'] as const) {
            const sd = (border as any)[side];
            if (sd?.style) sides[side] = { style: sd.style, color: parseArgbColor(sd.color) };
          }

          rowStyles.push({
            value: val,
            formattedText,
            richTextRuns,
            isFormulaFallback,
            numFmt,
            rawType,
            textColor,
            bgColor,
            bold: !!font.bold,
            italic: !!font.italic,
            fontName: font.name,
            fontSize: font.size,
            valign: alignment.vertical === 'top' || alignment.vertical === 'middle' ? alignment.vertical : 'bottom',
            wrap: !!alignment.wrapText,
            align,
            underline: !!font.underline && font.underline !== 'none',
            strike: !!font.strike,
            shrink: !!alignment.shrinkToFit,
            indent: alignment.indent || 0,
            rotation: alignment.textRotation || undefined,
            border: hasBorder ? {
              top: !!border.top?.style,
              bottom: !!border.bottom?.style,
              left: !!border.left?.style,
              right: !!border.right?.style,
              borderColor,
              sides,
            } : undefined,
          });
        }
        rows.push(rowVals);
        sheetStyles.push(rowStyles);
      }

      sheets[sName] = rows;
      cellStyles[sName] = sheetStyles;

      const sheetMerges: CellMergeRange[] = [];
      if (ws.model && ws.model.merges && Array.isArray(ws.model.merges)) {
        ws.model.merges.forEach((mStr: string) => {
          const parts = mStr.split(':');
          if (parts.length === 2) {
            const startCell = ws.getCell(parts[0]);
            const endCell = ws.getCell(parts[1]);
            sheetMerges.push({
              s: { r: Number(startCell.row) - 1, c: Number(startCell.col) - 1 },
              e: { r: Number(endCell.row) - 1, c: Number(endCell.col) - 1 },
            });
          }
        });
      }
      merges[sName] = sheetMerges;
    });

    const parsedWb: ParsedWorkbook = {
      sheetNames: sheetNames.length > 0 ? sheetNames : ['Sheet1'],
      sheets: Object.keys(sheets).length > 0 ? sheets : { Sheet1: [] },
      cellStyles,
      merges,
      hasDetailedStyles: true,
      colWidths,
      rowHeights,
      hiddenRows,
      hiddenCols,
      layouts,
      printSetups,
    };

    if (dataSignature) {
      excelCache.set(dataSignature, parsedWb);
    }

    return parsedWb;
  } catch (err) {
    console.warn('[parseExcelWorkbookWithStyles] ExcelJS 스타일 파싱 실패 (cacheKey: ' + cacheKey + '):', err);
    return parseExcelWorkbook(dataOrUrl, cacheKey);
  }
}

/**
 * 특정 시트의 테이블 헤더 및 바디 HTML을 앱 테마와 분리된 완전한 엑셀 룩앤필(기본 흰 바탕/검정 글자, 원본 서식 보존)로 생성합니다.
 */
export function renderExcelTableHtml(
  parsed: ParsedWorkbook,
  sheetName: string,
  maxRows = 12
): {
  tableHeaderHtml: string;
  tableBodyHtml: string;
  colCount: number;
  totalRows: number;
} {
  const allRows = parsed.sheets[sheetName] || [];
  const sheetStyles = parsed.cellStyles?.[sheetName];
  const sheetMerges = parsed.merges?.[sheetName] || [];
  const sheetColWidths = parsed.colWidths?.[sheetName] || [];
  const sheetRowHeights = parsed.rowHeights?.[sheetName] || [];
  const hiddenRowSet = new Set(parsed.hiddenRows?.[sheetName] || []);
  const hiddenColSet = new Set(parsed.hiddenCols?.[sheetName] || []);
  const layout = parsed.layouts?.[sheetName];
  // 병합이 숨긴 행·열을 걸치면 보이는 칸 수만큼만 합친다
  const visibleSpan = (start: number, span: number, hidden: Set<number>) => {
    let n = 0;
    for (let i = start; i < start + span; i++) if (!hidden.has(i)) n++;
    return n;
  };

  // 보이는 내용(값·테두리·배경색)이 있는 범위까지만 표시 (서식만 있는 빈 칸은 제외)
  let lastRow = -1;
  let lastCol = -1;
  allRows.forEach((r, rIdx) => {
    const rs = sheetStyles?.[rIdx];
    const len = Math.max(r.length, rs?.length || 0);
    for (let c = 0; c < len; c++) {
      if (isVisibleCell(r[c], rs?.[c])) {
        if (rIdx > lastRow) lastRow = rIdx;
        if (c > lastCol) lastCol = c;
      }
    }
  });
  sheetMerges.forEach((m) => {
    lastRow = Math.max(lastRow, m.e.r);
    lastCol = Math.max(lastCol, m.e.c);
  });
  layout?.images.forEach((im) => {
    lastRow = Math.max(lastRow, im.to.row);
    lastCol = Math.max(lastCol, im.to.column);
  });
  const rows = allRows.slice(0, Math.max(lastRow + 1, 1));
  const totalRows = lastRow >= 0 ? lastRow + 1 : 0;
  const colCount = Math.max(lastCol + 1, 1);
  const previewRows = rows.slice(0, maxRows);
  const mergeMap = buildMergeMap(sheetMerges);
  const imagesAt = placeImages(parsed, sheetName, mergeMap);
  // 원본 열 너비를 지키면서 남는 폭은 맨 오른쪽 빈 열이 채운다
  const filler = (tag: 'th' | 'td') =>
    layout ? `<${tag} class="excel-filler" style="padding: 0 !important; min-width: 0 !important; border: none !important; background-color: #ffffff !important;"></${tag}>` : '';

  const colHeaders = Array.from({ length: colCount })
    .map((_, cIdx) => {
      if (hiddenColSet.has(cIdx)) return '';
      const w = sheetColWidths[cIdx] ?? layout?.defaultColPx;
      const widthCss = w ? `width: ${w}px; min-width: ${w}px; max-width: ${w}px;` : 'min-width: 85px;';
      return `<th class="excel-th" style="padding: 6px ${layout ? '0 !important' : '12px'}; font-family: monospace; font-size: 11px; font-weight: 600; color: #334155 !important; background-color: #f1f5f9 !important; border-right: 1px solid #cbd5e1 !important; border-bottom: 1px solid #cbd5e1 !important; ${widthCss} text-align: center !important; user-select: none;">${getColumnLabel(cIdx)}</th>`;
    })
    .join('');

  const tableHeaderHtml = `
    <thead style="background-color: #f1f5f9 !important; position: sticky; top: 0; z-index: 10;">
      <tr>
        <th class="excel-th-num" style="width: 40px; min-width: 40px; padding: 6px 8px; text-align: center !important; font-size: 10px; font-weight: 700; color: #64748b !important; background-color: #e2e8f0 !important; border-right: 1px solid #cbd5e1 !important; border-bottom: 1px solid #cbd5e1 !important; position: sticky; left: 0; z-index: 20; user-select: none;">#</th>
        ${colHeaders}${filler('th')}
      </tr>
    </thead>
  `;

  const tableBodyHtml = previewRows
    .map((row, rIdx) => {
      if (hiddenRowSet.has(rIdx)) return '';
      const cellsHtml: string[] = [];
      const rowStyle = sheetStyles ? sheetStyles[rIdx] : undefined;

      for (let cIdx = 0; cIdx < colCount; cIdx++) {
        const mergeInfo = mergeMap.get(`${rIdx},${cIdx}`);
        if (mergeInfo?.isCovered || hiddenColSet.has(cIdx)) {
          continue;
        }

        const colSpan = mergeInfo ? visibleSpan(cIdx, mergeInfo.colSpan, hiddenColSet) : 1;
        const rowSpan = mergeInfo ? visibleSpan(rIdx, Math.min(mergeInfo.rowSpan, previewRows.length - rIdx), hiddenRowSet) : 1;
        const colSpanAttr = colSpan > 1 ? ` colspan="${colSpan}"` : '';
        const rowSpanAttr = rowSpan > 1 ? ` rowspan="${rowSpan}"` : '';
        const isMerged = mergeInfo && (mergeInfo.colSpan > 1 || mergeInfo.rowSpan > 1);

        const cellVisual = rowStyle ? rowStyle[cIdx] : undefined;
        // 기본 바탕 흰색, 기본 글자 검정(rgb(0,0,0)), 원본 지정 색상이 있으면 원본 색상 적용
        const effectiveBg = cellVisual?.bgColor || (isMerged && !layout ? '#f8fafc' : '#ffffff');
        const effectiveColor = cellVisual?.isFormulaFallback
          ? '#94a3b8'
          : (cellVisual?.textColor || '#000000');
        const isBold = cellVisual?.bold !== undefined ? cellVisual.bold : isMerged;
        // 원래 값 형식 기준 정렬 적용
        const textAlign = cellVisual?.align || 'left';
        const borderColor = cellVisual?.border?.borderColor || '#e2e8f0';

        // 셀 내부 내용: RichText run 렌더링 지원
        let cellInnerHtml = '';
        if (cellVisual?.richTextRuns && cellVisual.richTextRuns.length > 0) {
          cellInnerHtml = cellVisual.richTextRuns
            .map((run) => {
              const runColor = run.color ? `color: ${run.color} !important;` : 'color: inherit !important;';
              const runWeight = run.bold ? 'font-weight: 700 !important;' : 'font-weight: inherit !important;';
              const runStyle = run.italic ? 'font-style: italic !important;' : '';
              return `<span style="${runColor} ${runWeight} ${runStyle}">${run.text}</span>`;
            })
            .join('');
        } else {
          const textVal = cellVisual?.formattedText !== undefined
            ? cellVisual.formattedText
            : (row[cIdx] !== undefined && row[cIdx] !== null ? String(row[cIdx]) : '');
          cellInnerHtml = textVal;
        }

        // 테두리: 원본에 지정된 변은 실제 종류·색으로, 나머지는 연한 격자선
        const sides = cellVisual?.border?.sides;
        let borderCssText: string;
        if (sides) {
          const grid = '1px solid #e2e8f0';
          borderCssText =
            `border-top: ${sides.top ? borderCss(sides.top.style, sides.top.color) : grid} !important; ` +
            `border-bottom: ${sides.bottom ? borderCss(sides.bottom.style, sides.bottom.color) : grid} !important; ` +
            `border-left: ${sides.left ? borderCss(sides.left.style, sides.left.color) : grid} !important; ` +
            `border-right: ${sides.right ? borderCss(sides.right.style, sides.right.color) : grid} !important;`;
        } else {
          borderCssText = `border-right: 1px solid ${borderColor} !important; border-bottom: 1px solid ${borderColor} !important;`;
        }
        if (layout) {
          const look = cellLook(sheetStyles, layout, rIdx, cIdx, mergeInfo?.rowSpan, mergeInfo?.colSpan);
          const pics = (imagesAt.get(`${rIdx},${cIdx}`) || [])
            .map((p) => `<img src="${p.image.dataUrl}" alt="" style="position: absolute; left: ${p.left}px; top: ${p.top}px; width: ${p.image.width}px; height: ${p.image.height}px; max-width: none !important; margin: 0 !important; padding: 0 !important; border: none !important; border-radius: 0 !important; box-shadow: none !important; background: none !important; z-index: 5; pointer-events: none;">`)
            .join('');
          const css = {
            'background-color': effectiveBg,
            color: effectiveColor,
            'font-weight': isBold ? '700' : '400',
            'font-style': cellVisual?.italic ? 'italic' : 'normal',
            'text-align': textAlign,
            'font-family': look.fontFamily,
            'font-size': look.fontSize,
            'line-height': look.lineHeight,
            padding: look.padding,
            'vertical-align': look.verticalAlign,
            'white-space': look.whiteSpace,
            'word-break': 'break-word',
            'min-width': '0',
            'max-width': colSpan > 1 ? 'none' : '0',
            'border-top': look.borderTop,
            'border-bottom': look.borderBottom,
            'border-left': look.borderLeft,
            'border-right': look.borderRight,
          };
          const cssText = Object.entries(css).map(([k, val]) => `${k}: ${val} !important;`).join(' ');
          // 옆 빈칸으로 이어지는 글자가 다음 칸의 흰 바탕에 가려지지 않게 위로 올린다
          const inner = look.whiteSpace === 'pre' && cellInnerHtml
            ? `<span style="position: relative; z-index: 1;">${cellInnerHtml}</span>`
            : cellInnerHtml;
          cellsHtml.push(
            `<td${colSpanAttr}${rowSpanAttr} class="excel-td" style="${pics ? 'position: relative; ' : ''}${cssText}">${inner}${pics}</td>`
          );
          continue;
        }

        const colW = sheetColWidths[cIdx];
        const widthCss = colW && !(mergeInfo && mergeInfo.colSpan > 1) ? `width: ${colW}px; max-width: ${colW}px;` : 'max-width: 320px;';

        const styleAttr = `style="background-color: ${effectiveBg} !important; color: ${effectiveColor} !important; font-weight: ${isBold ? '700' : '400'} !important; text-align: ${textAlign} !important; ${borderCssText} padding: 4px 8px; font-size: 12px; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; line-height: 1.4; word-break: break-word; white-space: pre-wrap; ${widthCss}"`;

        cellsHtml.push(
          `<td${colSpanAttr}${rowSpanAttr} class="excel-td" ${styleAttr}>${cellInnerHtml}</td>`
        );
      }

      const rowH = sheetRowHeights[rIdx] ?? layout?.defaultRowPx;
      return `
        <tr class="excel-tr" style="background-color: #ffffff;${layout ? ' border: none !important;' : ''}${rowH ? ` height: ${rowH}px;` : ''}">
          <td class="excel-td-num" style="padding: ${layout ? '0 8px !important' : '6px 8px'}; text-align: center !important; font-size: 10px; font-family: monospace; font-weight: 600; color: #64748b !important; background-color: #f8fafc !important; border-right: 1px solid #cbd5e1 !important; border-bottom: 1px solid #e2e8f0 !important; position: sticky; left: 0; z-index: 10; user-select: none;">${rIdx + 1}</td>
          ${cellsHtml.join('')}${filler('td')}
        </tr>
      `;
    })
    .join('');

  return { tableHeaderHtml, tableBodyHtml, colCount, totalRows };
}

/** 메모 본문 엑셀 카드에 미리 보여 주는 최대 행 수 (카드 안에서 세로 스크롤, 최대 높이 460px) */
export const INLINE_PREVIEW_ROWS = 50;

export async function switchExcelInlineSheet(
  cardElement: HTMLElement,
  sheetName: string,
  dataOrUrl: string
): Promise<void> {
  if (!cardElement || !sheetName || !dataOrUrl) return;

  const attId = cardElement.getAttribute('data-att-id') || '';
  let parsed: ParsedWorkbook;
  let isFailed = false;
  try {
    parsed = await parseExcelWorkbookWithStyles(dataOrUrl, attId);
    if (!parsed.hasDetailedStyles) {
      isFailed = true;
      console.warn('[switchExcelInlineSheet] 상세 서식 누락 (attId: ' + attId + ')');
    }
  } catch (err) {
    isFailed = true;
    console.warn('[switchExcelInlineSheet] 서식 적용 실패 (attId: ' + attId + '):', err);
    parsed = parseExcelWorkbook(dataOrUrl, attId);
  }

  const { tableHeaderHtml, tableBodyHtml, colCount, totalRows } = renderExcelTableHtml(parsed, sheetName, INLINE_PREVIEW_ROWS);

  const tableEl = cardElement.querySelector<HTMLTableElement>('table');
  if (tableEl) {
    const thead = tableEl.querySelector('thead');
    if (thead) {
      thead.innerHTML = tableHeaderHtml.replace(/<thead[^>]*>/, '').replace(/<\/thead>/, '');
    } else {
      tableEl.insertAdjacentHTML('afterbegin', tableHeaderHtml);
    }

    const tbody = tableEl.querySelector('tbody');
    if (tbody) {
      tbody.innerHTML = tableBodyHtml;
    }
  }

  cardElement.querySelectorAll<HTMLElement>('.excel-sheet-pill').forEach((pill) => {
    const pName = pill.getAttribute('data-sheet-name');
    if (pName === sheetName) {
      pill.className = 'excel-sheet-pill px-2.5 py-1 text-[11px] font-semibold rounded-md shrink-0 whitespace-nowrap transition-all cursor-pointer bg-emerald-500/20 text-emerald-300 border border-emerald-500/40 shadow-xs';
      pill.setAttribute('data-active', 'true');
    } else {
      pill.className = 'excel-sheet-pill px-2.5 py-1 text-[11px] font-semibold rounded-md shrink-0 whitespace-nowrap transition-all cursor-pointer bg-slate-800 text-slate-400 hover:text-slate-200 border border-slate-700/60';
      pill.removeAttribute('data-active');
    }
  });

  const footerSpan = cardElement.querySelector<HTMLElement>('.excel-footer-info');
  if (footerSpan) {
    const unstyledBadge = isFailed ? ' • <span class="text-amber-400 font-semibold">(서식 미적용)</span>' : '';
    footerSpan.innerHTML = `전체 ${totalRows}개 행 • ${colCount}개 열 ${totalRows > INLINE_PREVIEW_ROWS ? `(상위 ${INLINE_PREVIEW_ROWS}개 행 미리보기)` : ''}${unstyledBadge}`;
  }
}

export async function hydrateExcelInlineStyles(
  container: HTMLElement,
  getAttachmentData: (attId: string, fileName?: string) => string | undefined
): Promise<void> {
  if (!container) return;

  const cards = container.querySelectorAll<HTMLElement>('.excel-inline-viewer');
  for (const card of Array.from(cards)) {
    const attId = card.getAttribute('data-att-id') || '';
    const fileName = card.getAttribute('data-file-name') || '';
    const footerSpan = card.querySelector<HTMLElement>('.excel-footer-info');
    const data = getAttachmentData(attId, fileName);
    if (!data) {
      console.warn('[hydrateExcelInlineStyles] 첨부 데이터 없음 (attId: ' + attId + ', fileName: ' + fileName + ')');
      if (footerSpan && !footerSpan.innerHTML.includes('(서식 미적용)')) {
        footerSpan.innerHTML += ' • <span class="text-amber-400 font-semibold">(서식 미적용)</span>';
      }
      continue;
    }

    const pills = Array.from(card.querySelectorAll<HTMLElement>('.excel-sheet-pill'));
    const activePill = pills.find(
      (p) => p.classList.contains('bg-emerald-500/20') || p.getAttribute('data-active') === 'true'
    ) || pills[0];
    const sheetName = activePill?.getAttribute('data-sheet-name') || undefined;

    try {
      const styledWb = await parseExcelWorkbookWithStyles(data, attId);
      if (!styledWb.hasDetailedStyles) {
        console.warn('[hydrateExcelInlineStyles] 상세 서식 누락 (attId: ' + attId + ')');
        if (footerSpan && !footerSpan.innerHTML.includes('(서식 미적용)')) {
          footerSpan.innerHTML += ' • <span class="text-amber-400 font-semibold">(서식 미적용)</span>';
        }
      } else {
        if (footerSpan) {
          footerSpan.innerHTML = footerSpan.innerHTML.replace(/\s*•\s*<span[^>]*>\(서식 미적용\)<\/span>/g, '');
        }
      }

      const targetSheet = sheetName || styledWb.sheetNames[0] || 'Sheet1';
      if (isIdbBlobRef(data) || styledWb.cellStyles?.[targetSheet]) {
        const { tableHeaderHtml, tableBodyHtml, colCount, totalRows } = renderExcelTableHtml(styledWb, targetSheet, INLINE_PREVIEW_ROWS);
        const tableEl = card.querySelector<HTMLTableElement>('table');
        if (tableEl) {
          const thead = tableEl.querySelector('thead');
          if (thead) {
            thead.innerHTML = tableHeaderHtml.replace(/<thead[^>]*>/, '').replace(/<\/thead>/, '');
          }
          const tbody = tableEl.querySelector('tbody');
          if (tbody) {
            tbody.innerHTML = tableBodyHtml;
          }
        }
        if (isIdbBlobRef(data) && footerSpan) {
          footerSpan.innerHTML = `전체 ${totalRows}개 행 • ${colCount}개 열 ${totalRows > INLINE_PREVIEW_ROWS ? `(상위 ${INLINE_PREVIEW_ROWS}개 행 미리보기)` : ''}`;
        }
      }
    } catch (err) {
      console.warn('[hydrateExcelInlineStyles] 서식 하이드레이션 실패 (attId: ' + attId + '):', err);
      if (footerSpan && !footerSpan.innerHTML.includes('(서식 미적용)')) {
        footerSpan.innerHTML += ' • <span class="text-amber-400 font-semibold">(서식 미적용)</span>';
      }
    }
  }
}
