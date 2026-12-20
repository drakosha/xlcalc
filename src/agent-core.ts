/**
 * Core implementation of `xlcalc/agent`: workbook inspection, range reads, creation,
 * dry-run preview, atomic kept editing with optimistic base SHA-256 checks and Agile encryption,
 * post-edit verification, and stateful undo/redo sessions.
 */
import type {
  AddressMove,
  AutoFilter,
  Book,
  BookInput,
  BookSnapshot,
  CellInput,
  CellIssueDetail,
  CellLink,
  CellNote,
  CellResult,
  CellStyle,
  CellValue,
  Clock,
  Color,
  ColumnInput,
  ComputeResult,
  ErrorCode,
  FrozenPanes,
  NameInput,
  RowInput,
  Session,
  SessionHistory,
  SheetInput,
  TableInput,
} from './contract.js'
import { cellAddress, parseCell, parseRange, rangeAddress } from './a1.js'
import { caseKey } from './collate.js'
import type { DateSystem } from './dates.js'
import { currentClock } from './env.js'
import { compute, createSession, sameValue, colLetters, type CellReadField, type RangeRef, type ReadCell } from './index.js'
import { checkClock } from './input.js'
import { InputError } from './input-error.js'
import { array, checkBoolean, checkNumber, checkOneOf, checkString, isObject, object, onlyKeys, onlyOptions } from './input/basic.js'
import { optionalLocale } from './locale/load.js'
import { formatCodeIn } from './locale/rules.js'
import type { Locale } from './locale/types.js'
import { layerOf } from './looks/sheet.js'
import { enCode } from './numfmt/builtin.js'
import { strictMethods } from './strict-args.js'
import { readXlsxCharts } from './xlsx-charts.js'
import { decryptWorkbook, encryptWorkbook, inspectWorkbookEncryption, isEncryptedWorkbook, type DecryptLimits, type EncryptOptions, type EncryptionSummary } from './xlsx-crypto.js'
import { inspectKept, openKept, writeKept } from './xlsx-keep.js'
import { readXlsx, writeXlsx } from './xlsx.js'
import { fileBytes } from './xlsx/read/book.js'
import type { XlsxCached, XlsxCachedCell, XlsxIssue, XlsxLimits } from './xlsx/types.js'
import { CARRIER_PREFIX } from './xlsx/write/book.js'
import { sha256BytesHex } from './agent-hash.js'
import {
  AgentError,
  executeWorkbookOperations,
  hasCarrierPrefix,
  isCarrierName,
  matrixCellToPatch,
  type SheetVisualEvent,
  type WorkbookMatrixCell,
  type WorkbookPatchOp,
} from './agent-ops.js'

const DEFAULT_MAX_CELLS = 10_000
const MAX_ALLOWED_CELLS = 1_000_000
const DEFAULT_MAX_CHANGES = 1_000
const DEFAULT_MAX_ERRORS = 100
const DEFAULT_MAX_UNDO = 50

/** Encryption parameters excluding the password itself. */
export type WorkbookEncryptionOptions = Omit<EncryptOptions, 'password'>

/** Common options shared across workbook read and edit calls. */
export interface WorkbookReadCommonOptions {
  /** Password for an encrypted workbook. */
  password?: string
  /** Locale tag or object for display formatting and issue messages. */
  locale?: string | Locale
  /** ZIP inflation limits when reading the workbook. */
  limits?: XlsxLimits
  /** Decryption limits for encrypted workbooks. */
  cryptoLimits?: DecryptLimits
  /** Skip Agile HMAC integrity verification during decryption. */
  skipIntegrityCheck?: boolean
  /** Deterministic clock for formula evaluation. */
  clock?: Clock
}

/** Options for `inspectWorkbook`. */
export interface InspectWorkbookOptions extends WorkbookReadCommonOptions {
  /** Recalculate formulas before inspecting (true by default). */
  recalculate?: boolean
  /** Maximum number of formula errors returned in `errors` (100 by default). */
  maxErrors?: number
}

/** Summary of a formula error or cycle cell in a workbook. */
export interface WorkbookCellError {
  /** Sheet name. */
  sheet: string
  /** A1 cell address. */
  cell: string
  /** Excel error code. */
  error: ErrorCode
  /** Canonical formula text when the cell holds a formula. */
  formula?: string
  /** Diagnostic message when available. */
  message?: string
}

/** Summary of a single worksheet returned by `inspectWorkbook`. */
export interface WorkbookSheetSummary {
  /** Sheet name. */
  name: string
  /** Zero-based position in the workbook. */
  index: number
  /** Sheet visibility state: `false` (visible), `true` (hidden), or `'very'` (very hidden). */
  hidden: false | true | 'very'
  /** Used A1 range (`A1:D10`), or `null` when the sheet is empty. */
  usedRange: string | null
  /** Last used 1-based row number (0 when empty). */
  rowCount: number
  /** Last used 1-based column number (0 when empty). */
  columnCount: number
  /** Count of non-empty cells in the sheet. */
  cellCount: number
  /** Count of formula cells in the sheet. */
  formulaCount: number
  /** Count of cells currently evaluating to an error. */
  errorCount: number
  /** Merged cell ranges on the sheet. */
  mergedRanges: string[]
  /** Tables defined on the sheet. */
  tables: { name: string; range: string; columns: string[]; headers: boolean; totals: boolean }[]
  /** PivotTables placed on the sheet. */
  pivotTables: { name: string; range: string }[]
  /** Charts anchored on the sheet. */
  charts: { name: string; title?: string; families: string[] }[]
  /** Whether the sheet has an AutoFilter configured. */
  hasAutoFilter: boolean
  /** Frozen panes configuration, when set. */
  frozen?: FrozenPanes
  /** Cell addresses that hold formatted rich-text runs in the original file. */
  formattedTextCells: string[]
}

/** Defined name summary returned by `inspectWorkbook`. */
export interface WorkbookDefinedNameSummary {
  /** Name identifier. */
  name: string
  /** Formula or range reference the name points to. */
  ref: string
  /** Owning sheet name for sheet-scoped names. */
  scope?: string
  /** Whether the name is hidden. */
  hidden?: boolean
}

/** Structural and calculation overview returned by `inspectWorkbook` and `WorkbookSession.inspect`. */
export interface WorkbookInspection {
  /** Lower-case hex SHA-256 digest of the workbook bytes. */
  base: string
  /** Whether the workbook bytes are password-encrypted. */
  encrypted: boolean
  /** Encryption metadata when `encrypted` is true. */
  encryption?: EncryptionSummary
  /** Workbook locale tag when configured. */
  locale?: string
  /** Workbook date system (`1900` or `1904`). */
  dateSystem: DateSystem
  /** Total number of sheets. */
  sheetCount: number
  /** Per-sheet summaries in workbook order. */
  sheets: WorkbookSheetSummary[]
  /** User-defined names (excluding internal keep carriers). */
  names: WorkbookDefinedNameSummary[]
  /** Aggregate workbook counts. */
  totals: {
    cells: number
    formulas: number
    errors: number
    tables: number
    pivotTables: number
    charts: number
    names: number
  }
  /** Formula errors found across the workbook, capped by `maxErrors`. */
  errors: WorkbookCellError[]
  /** True when more errors exist than `maxErrors`. */
  errorsTruncated: boolean
  /** Issues reported when reading the workbook file. */
  issues: XlsxIssue[]
  /** Deterministic hash of computed cell values (empty string when `recalculate` is false). */
  valuesHash: string
}

/** Options for `readWorkbookRange`. */
export interface ReadWorkbookRangeOptions extends WorkbookReadCommonOptions {
  /** Sheet name (case-insensitive) or 0-based index; defaults to the first sheet. */
  sheet?: string | number
  /** A1 range (`A1:D20`, `B2`, `A:C`, `1:10`); defaults to the sheet's used range. */
  range?: string
  /** Maximum number of cells allowed in the resolved range (10,000 by default). */
  maxCells?: number
  /** Include empty cells in `cells` (false by default). */
  includeEmpty?: boolean
  /** Include a 2D `rows` matrix of values (true by default). */
  includeMatrix?: boolean
  /** Recalculate formulas before reading (true by default). */
  recalculate?: boolean
}

/** Coarse value classification for a cell read by `readWorkbookRange`. */
export type WorkbookCellValueType = 'empty' | 'number' | 'string' | 'boolean' | 'error'

/** A single cell entry returned by `readWorkbookRange`. */
export interface WorkbookRangeCell {
  /** A1 cell address. */
  cell: string
  /** 1-based row number. */
  row: number
  /** 1-based column number. */
  col: number
  /** Computed or cached cell value. */
  value: CellValue
  /** Coarse value kind. */
  type: WorkbookCellValueType
  /** Formatted display text when available. */
  text?: string
  /** Formula without leading `=`, when the cell contains a formula. */
  formula?: string
  /** Effective number format code, when present. */
  numberFormat?: string
  /** Resolved cell style object, when non-empty. */
  style?: CellStyle
  /** Cell note, when present. */
  note?: CellNote
  /** Cell hyperlink, when present. */
  link?: CellLink
  /** Error or circular-reference diagnostic, when present. */
  issue?: CellIssueDetail
  /** Spill target range for dynamic or legacy array formulas. */
  spill?: string
  /** Origin cell address when this cell holds a spilled array element. */
  spillOf?: string
}

/** Result returned by `readWorkbookRange` and `WorkbookSession.readRange`. */
export interface WorkbookRangeRead {
  /** Lower-case hex SHA-256 digest of the workbook bytes. */
  base: string
  /** Resolved sheet name. */
  sheet: string
  /** Normalized A1 range read, or `null` if the sheet is empty and no explicit range was passed. */
  range: string | null
  /** Inclusive 1-based bounds of the read range, or `null` when empty. */
  bounds: { top: number; left: number; bottom: number; right: number } | null
  /** Number of rows in the resolved range. */
  rowCount: number
  /** Number of columns in the resolved range. */
  columnCount: number
  /** Detailed cell records in row-major order. */
  cells: WorkbookRangeCell[]
  /** 2D matrix of cell values in row-major order, included unless `includeMatrix` is false. */
  rows?: CellValue[][]
}

/** Sheet specification accepted by `createWorkbook`. */
export interface CreateWorkbookSheetInput {
  /** Worksheet name. */
  name: string
  /** Optional initial cells keyed by A1 address. */
  cells?: Record<string, CellInput>
  /** Optional 2D matrix of values or cell specs written starting at `A1` (merged before `cells`). */
  rows?: WorkbookMatrixCell[][]
  /** Interpret leading `=` strings inside `rows` as formulas (false by default). */
  interpretFormulas?: boolean
  /** Column settings keyed by letter or span (`A`, `B:D`). */
  columns?: Record<string, ColumnInput>
  /** Row settings keyed by number or span (`1`, `2:10`). */
  rowsLayout?: Record<string, RowInput>
  /** Merged cell ranges (`A1:C1`). */
  merges?: string[]
  /** Tables on the sheet. */
  tables?: TableInput[]
  /** Frozen panes on the sheet. */
  frozen?: FrozenPanes
  /** AutoFilter on the sheet. */
  autoFilter?: AutoFilter
  /** Sheet tab color (`#RRGGBB`). */
  tabColor?: Color
}

/** Options for `createWorkbook`. */
export interface CreateWorkbookOptions {
  /** Initial sheets; defaults to a single empty sheet named `Sheet1`. */
  sheets?: CreateWorkbookSheetInput[]
  /** Workbook defined names. */
  names?: NameInput[]
  /** Workbook styles table. */
  styles?: CellStyle[]
  /** Optional patch operations applied immediately after initial sheet creation. */
  operations?: WorkbookPatchOp[]
  /** Workbook locale tag (`en-US`, `ru-RU`, etc.). */
  locale?: string
  /** Date system (`1900` by default). */
  dateSystem?: DateSystem
  /** Deterministic clock for initial calculation. */
  clock?: Clock
  /** Password to encrypt the created workbook (alias for `savePassword`). */
  password?: string
  /** Password to encrypt the created workbook (`null` forces unencrypted output). */
  savePassword?: string | null
  /** Agile encryption parameters when encrypting. */
  encryption?: WorkbookEncryptionOptions
}

/** Result returned by `createWorkbook`. */
export interface WorkbookCreated {
  /** Serialized `.xlsx` bytes (encrypted if a password was provided). */
  data: Uint8Array
  /** Lower-case hex SHA-256 digest of `data`. */
  base: string
  /** Whether `data` is password-protected. */
  encrypted: boolean
  /** Sheet names in workbook order. */
  sheets: string[]
  /** Deterministic hash of computed values. */
  valuesHash: string
  /** Formula errors present in the created workbook. */
  errors: WorkbookCellError[]
  /** Issues reported by `writeXlsx`. */
  issues: XlsxIssue[]
}

/** Single cell difference between before and after workbook states. */
export interface WorkbookCellDiff {
  /** Sheet name. */
  sheet: string
  /** A1 cell address. */
  cell: string
  /** Value before the edit (`null` when previously empty). */
  beforeValue: CellValue
  /** Value after the edit (`null` when cleared). */
  afterValue: CellValue
  /** Formula before the edit, when present. */
  beforeFormula?: string
  /** Formula after the edit, when present. */
  afterFormula?: string
}

/** Options for `previewWorkbookEdit`. */
export interface PreviewWorkbookEditOptions extends WorkbookReadCommonOptions {
  /** Expected SHA-256 hex digest of `input`; mismatches throw `AgentError` (`STALE_BASE`). */
  base?: string
  /** Maximum number of changed cells reported (1,000 by default). */
  maxChanges?: number
  /** Verify that `writeKept` can serialize the previewed changes without a `KeptRefusal` (true by default). */
  checkKeepWrite?: boolean
}

/** Dry-run report returned by `previewWorkbookEdit` and `WorkbookSession.preview`. */
export interface WorkbookEditPreview {
  /** Lower-case hex SHA-256 digest of the unmodified input workbook. */
  base: string
  /** Number of operations simulated. */
  operationsApplied: number
  /** Sheet names before applying operations. */
  sheetsBefore: string[]
  /** Sheet names after applying operations. */
  sheetsAfter: string[]
  /** Changed cells (capped by `maxChanges`). */
  changedCells: WorkbookCellDiff[]
  /** Total number of cells whose value or formula changed. */
  totalCellChanges: number
  /** True when `totalCellChanges` exceeded `maxChanges`. */
  truncated: boolean
  /** Whether recalculation ran after applying the operations. */
  recalculated: boolean
  /** Values hash before the edit. */
  valuesHashBefore: string
  /** Values hash after the edit. */
  valuesHashAfter: string
  /** Formula errors present before the edit. */
  errorsBefore: WorkbookCellError[]
  /** Formula errors present after the edit. */
  errorsAfter: WorkbookCellError[]
  /** Formula errors newly introduced by the edit. */
  newErrors: WorkbookCellError[]
  /** Formula errors resolved by the edit. */
  resolvedErrors: WorkbookCellError[]
  /** Sheets whose layout changed. */
  layoutChanged: string[]
  /** Structural address moves recorded during execution. */
  structureChanges: AddressMove[]
}

/** Options for `editWorkbook`. */
export interface EditWorkbookOptions extends WorkbookReadCommonOptions {
  /** Expected SHA-256 hex digest of `input`; mismatches throw `AgentError` (`STALE_BASE`). */
  base?: string
  /** Maximum number of changed cells reported (1,000 by default). */
  maxChanges?: number
  /** Set or change output password (`string`), remove encryption (`null`), or preserve input encryption (`undefined`). */
  savePassword?: string | null
  /** Agile encryption parameters when encrypting output. */
  encryption?: WorkbookEncryptionOptions
  /** Write recalculated cached formula values even when only cached values differed (true by default). */
  writeValues?: boolean
  /** Control `_xlfn.` formula prefix preservation (`keep` by default) or repair (`repair`). */
  prefixes?: 'keep' | 'repair'
}

/** Result returned by `editWorkbook`. */
export interface WorkbookEditResult {
  /** Updated `.xlsx` bytes. */
  data: Uint8Array
  /** Lower-case hex SHA-256 digest of the input bytes before editing. */
  beforeBase: string
  /** Lower-case hex SHA-256 digest of `data` after editing. */
  base: string
  /** Whether `data` is password-protected. */
  encrypted: boolean
  /** Number of operations applied. */
  operationsApplied: number
  /** Sheet names before the edit. */
  sheetsBefore: string[]
  /** Sheet names after the edit. */
  sheetsAfter: string[]
  /** Changed cells (capped by `maxChanges`). */
  changedCells: WorkbookCellDiff[]
  /** Total number of cells whose value or formula changed. */
  totalCellChanges: number
  /** True when `totalCellChanges` exceeded `maxChanges`. */
  truncated: boolean
  /** Values hash before the edit. */
  valuesHashBefore: string
  /** Values hash after the edit. */
  valuesHashAfter: string
  /** Formula errors before the edit. */
  errorsBefore: WorkbookCellError[]
  /** Formula errors after the edit. */
  errorsAfter: WorkbookCellError[]
  /** Formula errors newly introduced by the edit. */
  newErrors: WorkbookCellError[]
  /** Formula errors resolved by the edit. */
  resolvedErrors: WorkbookCellError[]
  /** Sheets whose layout changed. */
  layoutChanged: string[]
  /** Structural address moves recorded during execution. */
  structureChanges: AddressMove[]
  /** Writer issues reported by `writeKept`. */
  issues: XlsxIssue[]
}

/** Options for `verifyWorkbookEdit`. */
export interface VerifyWorkbookEditOptions extends WorkbookReadCommonOptions {
  /** Password for `before` (overrides `password`). */
  beforePassword?: string
  /** Password for `after` (overrides `password`; pass `null` when `after` is intentionally unencrypted). */
  afterPassword?: string | null
  /** Expected SHA-256 hex digest of `before`. */
  expectedBeforeBase?: string
  /** Expected SHA-256 hex digest of `after`. */
  expectedAfterBase?: string
  /** Mark verification failed (`ok: false`) if `after` introduces new formula errors (true by default). */
  failOnNewErrors?: boolean
  /** Mark verification failed (`ok: false`) if cached formula values in `after` do not match recalculated values (true by default). */
  verifyCachedValues?: boolean
  /** Maximum number of changed cells reported (1,000 by default). */
  maxChanges?: number
}

/** One diagnostic finding produced by `verifyWorkbookEdit`. */
export interface WorkbookVerificationFinding {
  /** Finding severity (`error` fails verification; `warning` is informational). */
  severity: 'error' | 'warning'
  /** Machine-readable finding code. */
  code: string
  /** Human-readable explanation. */
  message: string
  /** Relevant sheet name, when applicable. */
  sheet?: string
  /** Relevant A1 cell address, when applicable. */
  cell?: string
}

/** Formula cell whose stored cached value in `after` did not match its recalculated value. */
export interface WorkbookCachedMismatch {
  /** Sheet name. */
  sheet: string
  /** A1 cell address. */
  cell: string
  /** Value stored in the file's XML cache, or `undefined` when absent. */
  cached: CellValue | undefined
  /** Value recalculated by the engine. */
  computed: CellValue
}

/** Integrity and calculation verification report returned by `verifyWorkbookEdit`. */
export interface WorkbookEditVerification {
  /** True when the edited workbook reopened cleanly with no error-severity findings. */
  ok: boolean
  /** Lower-case hex SHA-256 digest of `before`. */
  beforeBase: string
  /** Lower-case hex SHA-256 digest of `after`. */
  afterBase: string
  /** True when `beforeBase !== afterBase`. */
  baseChanged: boolean
  /** Whether `before` is password-protected. */
  beforeEncrypted: boolean
  /** Whether `after` is password-protected. */
  afterEncrypted: boolean
  /** Sheet names in `before`. */
  sheetsBefore: string[]
  /** Sheet names in `after`. */
  sheetsAfter: string[]
  /** Sheets present in `after` that were not in `before`. */
  addedSheets: string[]
  /** Sheets present in `before` that were removed in `after`. */
  removedSheets: string[]
  /** Changed cells (capped by `maxChanges`). */
  changedCells: WorkbookCellDiff[]
  /** Total number of cells whose value or formula changed. */
  totalCellChanges: number
  /** True when `totalCellChanges` exceeded `maxChanges`. */
  truncated: boolean
  /** Values hash of `before`. */
  valuesHashBefore: string
  /** Values hash of `after`. */
  valuesHashAfter: string
  /** Formula errors in `before`. */
  errorsBefore: WorkbookCellError[]
  /** Formula errors in `after`. */
  errorsAfter: WorkbookCellError[]
  /** Formula errors newly introduced in `after`. */
  newErrors: WorkbookCellError[]
  /** Formula errors present in `before` and resolved in `after`. */
  resolvedErrors: WorkbookCellError[]
  /** Formula cells whose cached XML values differed from recalculated values. */
  cachedMismatches: WorkbookCachedMismatch[]
  /** Verification findings. */
  findings: WorkbookVerificationFinding[]
  /** Reader issues found when reopening `after`. */
  issues: XlsxIssue[]
}

/** Query and pagination options for `searchWorkbook`. */
export interface SearchWorkbookQuery {
  /** Text or wildcard pattern to search for. */
  query: string
  /** Sheet to restrict the search to. Ignored when `ranges` is given. */
  sheet?: string
  /** Range within `sheet` to search. Defaults to the sheet's used range. */
  range?: string
  /** Explicit ranges to search across one or more sheets. */
  ranges?: RangeRef[]
  /** What cell representation to search (`text`, `edit`, `formula`, or `value`). */
  in?: 'text' | 'edit' | 'formula' | 'value'
  /** Case-sensitive matching. */
  caseSensitive?: boolean
  /** Interpret Excel `*`, `?`, `~` wildcards. */
  wildcards?: boolean
  /** Match entire cell contents only. */
  wholeCell?: boolean
  /** Traverse cells column by column instead of row by row. */
  byColumns?: boolean
  /** Skip cells in hidden rows and columns. */
  skipHidden?: boolean
  /** Maximum number of matches to return (default 1000, max 10000). */
  maxCells?: number
  /** Continuation cursor from a previous page. */
  cursor?: string
  /** When true, count all matching cells even past `maxCells`. */
  count?: boolean
  /** Fields to include for each matching cell. */
  fields?: CellReadField[]
  /** Specific 1-based row numbers to include, ascending. */
  rows?: number[]
}

/** Result of searching cells in a workbook. */
export interface WorkbookSearchResult {
  /** SHA-256 hex digest of the input bytes. */
  base: string
  /** Ranges searched. */
  ranges: RangeRef[]
  /** Session revision (always `0` for stateless searches). */
  revision: number
  /** Clock used for the calculation. */
  clock: Clock
  /** Whether more matches remain beyond this page. */
  truncated: boolean
  /** Continuation cursor when `truncated` is true. */
  cursor?: string
  /** Total matching cells when `count` was requested. */
  total?: number
  /** Matching cells in Find order. */
  cells: ReadCell[]
}

const QUERY_KEYS = ['query', 'sheet', 'range', 'ranges', 'in', 'caseSensitive', 'wildcards', 'wholeCell', 'byColumns', 'skipHidden', 'maxCells', 'cursor', 'count', 'fields', 'rows'] as const

function usedRangeString(session: Session, sheetName: string): string | null {
  const extent = session.getUsedRange(sheetName)
  if (extent.rows === 0 || extent.columns === 0) return null
  return `A1:${colLetters(extent.columns)}${extent.rows}`
}

function searchInSession(
  base: string,
  session: Session,
  query: SearchWorkbookQuery,
  revision?: number,
): WorkbookSearchResult {
  const q = object(query, 'query', '{ query, ... }')
  onlyOptions(q, 'query', QUERY_KEYS)
  const text = checkString(q.query, 'query.query')
  if (q.sheet !== undefined) checkString(q.sheet, 'query.sheet')
  if (q.range !== undefined) checkString(q.range, 'query.range')
  if (q.range !== undefined && q.sheet === undefined) throw new InputError('query.range', 'a range requires a sheet')
  const ranges: RangeRef[] = q.ranges !== undefined
    ? (q.ranges as RangeRef[])
    : q.sheet !== undefined
      ? [{ sheet: q.sheet as string, range: (q.range as string | undefined) ?? usedRangeString(session, q.sheet as string) ?? 'A1:A1' }]
      : session.getBook().sheets.map((s) => ({ sheet: s.name, range: usedRangeString(session, s.name) ?? 'A1:A1' }))

  const opts = {
    ...(q.in !== undefined ? { in: q.in as SearchWorkbookQuery['in'] } : {}),
    ...(q.caseSensitive !== undefined ? { caseSensitive: q.caseSensitive as boolean } : {}),
    ...(q.wildcards !== undefined ? { wildcards: q.wildcards as boolean } : {}),
    ...(q.wholeCell !== undefined ? { wholeCell: q.wholeCell as boolean } : {}),
    ...(q.byColumns !== undefined ? { byColumns: q.byColumns as boolean } : {}),
    ...(q.skipHidden !== undefined ? { skipHidden: q.skipHidden as boolean } : {}),
    ...(q.maxCells !== undefined ? { maxCells: q.maxCells as number } : {}),
    ...(q.cursor !== undefined ? { cursor: q.cursor as string } : {}),
    ...(q.count !== undefined ? { count: q.count as boolean } : {}),
    ...(q.fields !== undefined ? { fields: q.fields as CellReadField[] } : {}),
    ...(q.rows !== undefined ? { rows: q.rows as number[] } : {}),
  }
  const res = session.findCells(ranges, text, Object.keys(opts).length ? opts : undefined)
  return {
    base,
    ranges,
    revision: revision ?? res.revision,
    clock: res.clock,
    truncated: res.truncated,
    ...(res.cursor !== undefined ? { cursor: res.cursor } : {}),
    ...(res.total !== undefined ? { total: res.total } : {}),
    cells: res.cells,
  }
}

/** Options for `openWorkbookSession`. */
export interface OpenWorkbookSessionOptions extends WorkbookReadCommonOptions {
  /** Expected SHA-256 hex digest of `input`; mismatches throw `AgentError` (`STALE_BASE`). */
  base?: string
  /** Maximum number of atomic undo batches kept in memory (50 by default, 0 to 1,000). */
  maxUndo?: number
}

/** Options for `WorkbookSession.inspect`. */
export interface WorkbookSessionInspectOptions {
  /** Maximum number of formula errors returned (100 by default). */
  maxErrors?: number
}

/** Options for `WorkbookSession.readRange`. */
export interface WorkbookSessionReadRangeOptions {
  /** Sheet name (case-insensitive) or 0-based index; defaults to the first sheet. */
  sheet?: string | number
  /** A1 range (`A1:D20`, `B2`, `A:C`, `1:10`); defaults to the sheet's used range. */
  range?: string
  /** Maximum number of cells allowed in the resolved range (10,000 by default). */
  maxCells?: number
  /** Include empty cells in `cells` (false by default). */
  includeEmpty?: boolean
  /** Include a 2D `rows` matrix of values (true by default). */
  includeMatrix?: boolean
}

/** Options for `WorkbookSession.apply` and `WorkbookSession.preview`. */
export interface WorkbookSessionApplyOptions {
  /** Optional expected session `base` hash for optimistic concurrency checks. */
  base?: string
  /** Maximum number of changed cells returned (1,000 by default). */
  maxChanges?: number
}

/** Options for `WorkbookSession.save`. */
export interface WorkbookSessionSaveOptions {
  /** Set false when exporting a copy. The session keeps its base, password and dirty state. */
  commitState?: boolean
  /** Persist serialized bytes before committing the saved state. A rejection leaves the session unchanged. */
  persist?: (data: Uint8Array) => Promise<void>
  /** Set or change output password (`string`), remove encryption (`null`), or preserve input encryption (`undefined`). */
  savePassword?: string | null
  /** Agile encryption parameters when encrypting output. */
  encryption?: WorkbookEncryptionOptions
  /** Write recalculated cached formula values even when only cached values differed (true by default). */
  writeValues?: boolean
  /** Control `_xlfn.` formula prefix preservation (`keep` by default) or repair (`repair`). */
  prefixes?: 'keep' | 'repair'
  /** Locale tag or object for writer issue messages. */
  locale?: string | Locale
}

/** Result returned by `WorkbookSession.apply`. */
export interface WorkbookSessionApplyResult extends WorkbookEditPreview {
  /** Session revision after applying the batch. */
  revision: number
  /** Current undo and redo stack depths. */
  history: SessionHistory
}

/** Result returned by `WorkbookSession.undo` and `WorkbookSession.redo`. */
export interface WorkbookSessionUndoResult {
  /** Session revision after undo or redo. */
  revision: number
  /** Current undo and redo stack depths. */
  history: SessionHistory
  /** Deterministic hash of computed values after restoring state. */
  valuesHash: string
  /** Sheet names in workbook order. */
  sheets: string[]
  /** Formula errors present after restoring state. */
  errors: WorkbookCellError[]
}

/** Result returned by `WorkbookSession.save`. */
export interface WorkbookSessionSaveResult {
  /** Saved `.xlsx` bytes. */
  data: Uint8Array
  /** SHA-256 hex digest before this save. */
  beforeBase: string
  /** SHA-256 hex digest of `data`. */
  base: string
  /** Whether `data` is password-protected. */
  encrypted: boolean
  /** Session revision that was saved. */
  revision: number
  /** Deterministic hash of computed values. */
  valuesHash: string
  /** Formula errors present in the saved workbook. */
  errors: WorkbookCellError[]
  /** Writer issues reported by `writeKept`. */
  issues: XlsxIssue[]
}

/** Stateful workbook editing session built on `xlcalc/xlsx/keep` and `Session`, supporting atomic batches, undo/redo, and kept saves. */
export interface WorkbookSession {
  /** SHA-256 hex digest of the opened or last-saved bytes. */
  readonly base: string
  /** Monotonic edit revision counter (starts at 0). */
  readonly revision: number
  /** True when the session has unsaved edits relative to the opened or last-saved state. */
  readonly dirty: boolean
  /** Whether the underlying file was opened or last saved with password protection. */
  readonly encrypted: boolean
  /** True once `close()` has been called. */
  readonly closed: boolean
  /** Available undo and redo batch counts. */
  readonly history: SessionHistory
  /** Inspects the current live workbook state. */
  inspect(options?: WorkbookSessionInspectOptions): WorkbookInspection
  /** Find matching cells in the current revision, including unsaved edits. */
  search(query: SearchWorkbookQuery): WorkbookSearchResult
  /** Reads a cell range from the current live workbook state. */
  readRange(options?: WorkbookSessionReadRangeOptions): WorkbookRangeRead
  /** Simulates a batch of patch operations without mutating the live session. */
  preview(operations: WorkbookPatchOp[], options?: WorkbookSessionApplyOptions): WorkbookEditPreview
  /** Applies a batch of patch operations atomically (rolls back completely if any operation fails). */
  apply(operations: WorkbookPatchOp[], options?: WorkbookSessionApplyOptions): WorkbookSessionApplyResult
  /** Reverts the last applied batch, or returns `null` when nothing can be undone. */
  undo(): WorkbookSessionUndoResult | null
  /** Reapplies the last undone batch, or returns `null` when nothing can be redone. */
  redo(): WorkbookSessionUndoResult | null
  /** Saves the current state over the original kept `.xlsx` package, optionally encrypting or decrypting. */
  save(options?: WorkbookSessionSaveOptions): Promise<WorkbookSessionSaveResult>
  /** Releases the underlying session resources and marks the session closed. */
  close(): void
}

interface OpenedPackage {
  rawBytes: Uint8Array
  plainBytes: Uint8Array
  base: string
  encrypted: boolean
  encryption?: EncryptionSummary
}

interface KeptVisualMetadata {
  chartsBySheet: Map<string, { name: string; title?: string; families: string[] }[]>
  formattedTextBySheet: Map<string, string[]>
  issues: XlsxIssue[]
}

function checkXlsxLimits(v: unknown, path: string): XlsxLimits | undefined {
  if (v === undefined) return undefined
  const o = object(v, path, 'limits such as { entryBytes: 16777216, totalBytes: 67108864 }')
  onlyKeys(o, path, ['entryBytes', 'totalBytes', 'ratio'])
  if (o.entryBytes !== undefined) checkNumber(o.entryBytes, `${path}.entryBytes`, 1, Number.MAX_SAFE_INTEGER, true)
  if (o.totalBytes !== undefined) checkNumber(o.totalBytes, `${path}.totalBytes`, 1, Number.MAX_SAFE_INTEGER, true)
  if (o.ratio !== undefined) checkNumber(o.ratio, `${path}.ratio`, 1, Number.MAX_SAFE_INTEGER)
  return o as XlsxLimits
}

function checkCryptoLimits(v: unknown, path: string): DecryptLimits | undefined {
  if (v === undefined) return undefined
  const o = object(v, path, 'limits such as { maxPackageBytes: 67108864 }')
  onlyKeys(o, path, ['maxPackageBytes', 'maxSpinCount'])
  if (o.maxPackageBytes !== undefined) checkNumber(o.maxPackageBytes, `${path}.maxPackageBytes`, 1, Number.MAX_SAFE_INTEGER, true)
  if (o.maxSpinCount !== undefined) checkNumber(o.maxSpinCount, `${path}.maxSpinCount`, 0, Number.MAX_SAFE_INTEGER, true)
  return o as DecryptLimits
}

function checkCommonReadFields(o: Record<string, unknown>, path: string): void {
  if (o.password !== undefined) checkString(o.password, `${path}.password`)
  if (o.locale !== undefined) optionalLocale(o.locale, `${path}.locale`)
  if (o.limits !== undefined) checkXlsxLimits(o.limits, `${path}.limits`)
  if (o.cryptoLimits !== undefined) checkCryptoLimits(o.cryptoLimits, `${path}.cryptoLimits`)
  if (o.skipIntegrityCheck !== undefined) checkBoolean(o.skipIntegrityCheck, `${path}.skipIntegrityCheck`)
  if (o.clock !== undefined) checkClock(o.clock, `${path}.clock`)
}

function checkSavePasswordField(v: unknown, path: string): string | null | undefined {
  if (v === undefined || v === null) return v
  return checkString(v, path)
}

function checkEncryptionOptions(v: unknown, path: string): WorkbookEncryptionOptions | undefined {
  if (v === undefined) return undefined
  const o = object(v, path, 'encryption options such as { keyBits: 256, spinCount: 100000 }')
  onlyKeys(o, path, ['scheme', 'keyBits', 'hashAlgorithm', 'spinCount'])
  if (o.scheme !== undefined) checkOneOf(o.scheme, `${path}.scheme`, ['agile'])
  if (o.keyBits !== undefined) checkOneOf(o.keyBits, `${path}.keyBits`, [128, 256])
  if (o.hashAlgorithm !== undefined) checkOneOf(o.hashAlgorithm, `${path}.hashAlgorithm`, ['SHA256', 'SHA512'])
  if (o.spinCount !== undefined) checkNumber(o.spinCount, `${path}.spinCount`, 0, 10_000_000, true)
  return o as WorkbookEncryptionOptions
}

function checkBaseOption(v: unknown, path: string): string | undefined {
  if (v === undefined) return undefined
  const s = checkString(v, path).trim()
  if (!s) throw new InputError(path, 'expected a non-empty SHA-256 hex string')
  return s.toLowerCase()
}

function assertBaseMatches(actualBase: string, expectedBase: string | undefined): void {
  if (expectedBase !== undefined && expectedBase !== actualBase) {
    throw new AgentError('STALE_BASE', `Workbook base hash mismatch: expected ${expectedBase}, got ${actualBase}`)
  }
}

async function openPackage(
  input: Uint8Array | ArrayBuffer,
  opts: {
    base?: string
    password?: string
    cryptoLimits?: DecryptLimits
    skipIntegrityCheck?: boolean
  },
): Promise<OpenedPackage> {
  // Always copy input bytes so later caller mutations cannot corrupt session state or hashes.
  const rawBytes = new Uint8Array(fileBytes(input))
  const base = sha256BytesHex(rawBytes)
  assertBaseMatches(base, opts.base)
  const encrypted = isEncryptedWorkbook(rawBytes)
  if (!encrypted) {
    return { rawBytes, plainBytes: rawBytes, base, encrypted: false }
  }
  if (opts.password === undefined) {
    throw new AgentError('PASSWORD_REQUIRED', 'Workbook is password-protected; provide password in options')
  }
  const encryption = inspectWorkbookEncryption(rawBytes, opts.cryptoLimits)
  const plainBytes = await decryptWorkbook(rawBytes, {
    password: opts.password,
    ...(opts.cryptoLimits !== undefined ? { limits: opts.cryptoLimits } : {}),
    ...(opts.skipIntegrityCheck !== undefined ? { skipIntegrityCheck: opts.skipIntegrityCheck } : {}),
  })
  return { rawBytes, plainBytes, base, encrypted: true, encryption }
}

function resolveSavePassword(
  savePassword: string | null | undefined,
  wasEncrypted: boolean,
  openPassword: string | undefined,
): string | undefined {
  if (savePassword === null) return undefined
  if (typeof savePassword === 'string') return savePassword
  return wasEncrypted ? openPassword : undefined
}

async function maybeEncryptOutput(
  plainBytes: Uint8Array,
  password: string | undefined,
  encryption: WorkbookEncryptionOptions | undefined,
): Promise<{ data: Uint8Array; encrypted: boolean }> {
  // Return an isolated copy when unencrypted so callers never alias input or session buffers.
  if (password === undefined) return { data: plainBytes.slice(), encrypted: false }
  const data = await encryptWorkbook(plainBytes, { ...(encryption ?? {}), password })
  return { data, encrypted: true }
}

function isErrorValue(v: CellValue): v is { error: ErrorCode } {
  return typeof v === 'object' && v !== null && 'error' in v
}

function cellValueType(v: CellValue): WorkbookCellValueType {
  if (v === null) return 'empty'
  if (typeof v === 'number') return 'number'
  if (typeof v === 'string') return 'string'
  if (typeof v === 'boolean') return 'boolean'
  return 'error'
}

function compareA1(a: string, b: string): number {
  const pa = parseCell(a)
  const pb = parseCell(b)
  if (pa && pb) return pa.row !== pb.row ? pa.row - pb.row : pa.col - pb.col
  return a < b ? -1 : a > b ? 1 : 0
}

function collectErrorsFromResult(
  result: ComputeResult | XlsxCached,
  book: Book,
): WorkbookCellError[] {
  const out: WorkbookCellError[] = []
  const seen = new Set<string>()
  const sheetByKey = new Map<string, { resSheet: (ComputeResult | XlsxCached)['sheets'][number]; bookSheet: Book['sheets'][number] | undefined }>()
  for (let i = 0; i < result.sheets.length; i++) {
    const resSheet = result.sheets[i]
    sheetByKey.set(caseKey(resSheet.name), { resSheet, bookSheet: book.sheets[i] })
  }

  if ('diagnostics' in result) {
    for (const d of result.diagnostics) {
      if (d.kind !== 'cell') continue
      const k = `${caseKey(d.sheet)}\0${d.cell}`
      if (seen.has(k)) continue
      seen.add(k)
      const entry = sheetByKey.get(caseKey(d.sheet))
      const resCell = entry?.resSheet.cells[d.cell]
      const formula = resCell && 'formula' in resCell && typeof resCell.formula === 'string'
        ? resCell.formula
        : entry?.bookSheet?.cells[d.cell]?.formula
      out.push({
        sheet: d.sheet,
        cell: d.cell,
        error: d.error,
        ...(formula !== undefined ? { formula } : {}),
        ...(d.reason ? { message: d.reason } : {}),
      })
    }
  }

  for (let i = 0; i < result.sheets.length; i++) {
    const resSheet = result.sheets[i]
    const bookSheet = book.sheets[i]
    const addrs = Object.keys(resSheet.cells).sort(compareA1)
    for (const addr of addrs) {
      const cell = resSheet.cells[addr]
      if (!isErrorValue(cell.value)) continue
      const k = `${caseKey(resSheet.name)}\0${addr}`
      if (seen.has(k)) continue
      seen.add(k)
      const formula = 'formula' in cell && typeof cell.formula === 'string'
        ? cell.formula
        : bookSheet?.cells[addr]?.formula
      out.push({
        sheet: resSheet.name,
        cell: addr,
        error: cell.value.error,
        ...(formula !== undefined ? { formula } : {}),
      })
    }
  }
  return out
}

function diffErrorSets(
  before: WorkbookCellError[],
  after: WorkbookCellError[],
): { newErrors: WorkbookCellError[]; resolvedErrors: WorkbookCellError[] } {
  const keyOf = (e: WorkbookCellError) => `${caseKey(e.sheet)}\0${e.cell}\0${e.error}`
  const beforeKeys = new Set(before.map(keyOf))
  const afterKeys = new Set(after.map(keyOf))
  return {
    newErrors: after.filter((e) => !beforeKeys.has(keyOf(e))),
    resolvedErrors: before.filter((e) => !afterKeys.has(keyOf(e))),
  }
}

function diffComputeSnapshots(
  beforeBook: Book,
  beforeResult: ComputeResult,
  afterBook: Book,
  afterResult: ComputeResult,
  maxChanges: number,
): { changedCells: WorkbookCellDiff[]; totalCellChanges: number; truncated: boolean } {
  const beforeSheetMap = new Map<string, { book: Book['sheets'][number]; result: ComputeResult['sheets'][number] }>()
  for (let i = 0; i < beforeResult.sheets.length; i++) {
    const s = beforeResult.sheets[i]
    beforeSheetMap.set(caseKey(s.name), { book: beforeBook.sheets[i], result: s })
  }
  const afterSheetMap = new Map<string, { book: Book['sheets'][number]; result: ComputeResult['sheets'][number] }>()
  for (let i = 0; i < afterResult.sheets.length; i++) {
    const s = afterResult.sheets[i]
    afterSheetMap.set(caseKey(s.name), { book: afterBook.sheets[i], result: s })
  }

  const orderedKeys: string[] = []
  const seen = new Set<string>()
  for (const s of afterResult.sheets) {
    const k = caseKey(s.name)
    if (!seen.has(k)) {
      seen.add(k)
      orderedKeys.push(k)
    }
  }
  for (const s of beforeResult.sheets) {
    const k = caseKey(s.name)
    if (!seen.has(k)) {
      seen.add(k)
      orderedKeys.push(k)
    }
  }

  const changedCells: WorkbookCellDiff[] = []
  let totalCellChanges = 0

  for (const k of orderedKeys) {
    const b = beforeSheetMap.get(k)
    const a = afterSheetMap.get(k)
    const sheetName = a?.result.name ?? b!.result.name
    const addrs = [...new Set<string>([
      ...Object.keys(b?.result.cells ?? {}),
      ...Object.keys(a?.result.cells ?? {}),
      ...Object.keys(b?.book.cells ?? {}),
      ...Object.keys(a?.book.cells ?? {}),
    ])].sort(compareA1)
    for (const addr of addrs) {
      const bVal: CellValue = b?.result.cells[addr]?.value ?? null
      const aVal: CellValue = a?.result.cells[addr]?.value ?? null
      const bFormula = b?.result.cells[addr]?.formula ?? b?.book.cells[addr]?.formula
      const aFormula = a?.result.cells[addr]?.formula ?? a?.book.cells[addr]?.formula
      if (sameValue(bVal, aVal) && bFormula === aFormula) continue
      totalCellChanges++
      if (changedCells.length < maxChanges) {
        changedCells.push({
          sheet: sheetName,
          cell: addr,
          beforeValue: bVal,
          afterValue: aVal,
          ...(bFormula !== undefined ? { beforeFormula: bFormula } : {}),
          ...(aFormula !== undefined ? { afterFormula: aFormula } : {}),
        })
      }
    }
  }

  return {
    changedCells,
    totalCellChanges,
    truncated: totalCellChanges > maxChanges,
  }
}

async function collectVisualMetadata(
  plainBytes: Uint8Array,
  limits: XlsxLimits | undefined,
  issues: XlsxIssue[],
): Promise<KeptVisualMetadata> {
  const chartsBySheet = new Map<string, { name: string; title?: string; families: string[] }[]>()
  const formattedTextBySheet = new Map<string, string[]>()

  try {
    const kept = await inspectKept(plainBytes, limits !== undefined ? { limits } : undefined)
    for (const s of kept.sheets) {
      formattedTextBySheet.set(caseKey(s.name), s.formattedText)
    }
  } catch {
    // non-critical visual metadata
  }

  try {
    const readCharts = await readXlsxCharts(plainBytes, limits !== undefined ? { limits } : undefined)
    for (const chart of readCharts.charts) {
      const key = caseKey(chart.frame.sheet)
      const list = chartsBySheet.get(key) ?? []
      const titleText = chart.title?.points
        .map((p) => (typeof p.value === 'string' || typeof p.value === 'number' ? String(p.value) : ''))
        .join('')
        .trim()
      list.push({
        name: chart.frame.name ?? chart.frame.id,
        ...(titleText ? { title: titleText } : {}),
        families: chart.groups.map((g) => g.type),
      })
      chartsBySheet.set(key, list)
    }
  } catch {
    // non-critical chart metadata
  }

  return { chartsBySheet, formattedTextBySheet, issues }
}

function cloneVisualMetadata(visual: KeptVisualMetadata): KeptVisualMetadata {
  const chartsBySheet = new Map<string, { name: string; title?: string; families: string[] }[]>()
  for (const [k, v] of visual.chartsBySheet) {
    chartsBySheet.set(k, v.map((c) => ({ ...c, families: [...c.families] })))
  }
  const formattedTextBySheet = new Map<string, string[]>()
  for (const [k, v] of visual.formattedTextBySheet) {
    formattedTextBySheet.set(k, [...v])
  }
  return { chartsBySheet, formattedTextBySheet, issues: [...visual.issues] }
}

function applySheetEventsToVisual(visual: KeptVisualMetadata, events: SheetVisualEvent[]): void {
  for (const ev of events) {
    if (ev.kind === 'rename') {
      const fromKey = caseKey(ev.from)
      const toKey = caseKey(ev.to)
      if (fromKey !== toKey) {
        const charts = visual.chartsBySheet.get(fromKey)
        if (charts !== undefined) {
          visual.chartsBySheet.delete(fromKey)
          visual.chartsBySheet.set(toKey, charts)
        }
        const formatted = visual.formattedTextBySheet.get(fromKey)
        if (formatted !== undefined) {
          visual.formattedTextBySheet.delete(fromKey)
          visual.formattedTextBySheet.set(toKey, formatted)
        }
      }
    } else if (ev.kind === 'delete') {
      const key = caseKey(ev.sheet)
      visual.chartsBySheet.delete(key)
      visual.formattedTextBySheet.delete(key)
    }
  }
}

function sheetCachedExtent(
  sheet: SheetInput,
  cachedSheet: { cells: Record<string, Pick<XlsxCachedCell, 'value' | 'spill' | 'spillOf'>> } | undefined,
): { rows: number; columns: number } {
  let rows = 0
  let columns = 0
  const reachRange = (ref: string) => {
    const parsed = parseRange(ref)
    if (parsed) {
      if (parsed.bottom > rows) rows = parsed.bottom
      if (parsed.right > columns) columns = parsed.right
    }
  }
  for (const addr of Object.keys(sheet.cells)) reachRange(addr)
  for (const [addr, cc] of Object.entries(cachedSheet?.cells ?? {})) {
    reachRange(addr)
    if (cc.spill !== undefined) reachRange(cc.spill)
  }
  for (const m of sheet.merges ?? []) reachRange(m)
  for (const t of sheet.tables ?? []) reachRange(t.range)
  const looked = layerOf(sheet)?.bounds()
  if (looked) {
    if (looked.r2 + 1 > rows) rows = looked.r2 + 1
    if (looked.c2 + 1 > columns) columns = looked.c2 + 1
  }
  return { rows, columns }
}

function buildInspection(
  book: Book,
  result: ComputeResult | XlsxCached,
  session: Session | undefined,
  meta: {
    base: string
    encrypted: boolean
    encryption?: EncryptionSummary
    visual: KeptVisualMetadata
    maxErrors: number
    valuesHash: string
  },
): WorkbookInspection {
  const allErrors = collectErrorsFromResult(result, book)
  const errorsBySheet = new Map<string, number>()
  for (const e of allErrors) {
    const k = caseKey(e.sheet)
    errorsBySheet.set(k, (errorsBySheet.get(k) ?? 0) + 1)
  }

  let totalCells = 0
  let totalFormulas = 0
  let totalTables = 0
  let totalPivots = 0
  let totalCharts = 0

  const sheets: WorkbookSheetSummary[] = book.sheets.map((sheet, index) => {
    const resSheet = result.sheets[index]
    let rowCount = 0
    let columnCount = 0
    if (session) {
      const extent = session.getUsedRange(sheet.name)
      rowCount = extent.rows
      columnCount = extent.columns
    } else {
      const extent = sheetCachedExtent(sheet, resSheet)
      rowCount = extent.rows
      columnCount = extent.columns
    }

    const usedRange = rowCount > 0 && columnCount > 0
      ? rangeAddress({ top: 1, left: 1, bottom: rowCount, right: columnCount })
      : null

    const cellAddrs = new Set([...Object.keys(sheet.cells), ...Object.keys(resSheet?.cells ?? {})])
    let cellCount = 0
    for (const addr of cellAddrs) {
      const resCell = resSheet?.cells[addr]
      const inpCell = sheet.cells[addr]
      const hasFormula = inpCell?.formula !== undefined || (resCell !== undefined && 'formula' in resCell && resCell.formula !== undefined)
      const val = resCell !== undefined ? resCell.value : (inpCell?.value ?? null)
      if (hasFormula || val !== null) cellCount++
    }
    let formulaCount = 0
    for (const c of Object.values(sheet.cells)) {
      if (c.formula !== undefined) formulaCount++
    }
    const errorCount = errorsBySheet.get(caseKey(sheet.name)) ?? 0
    const tables = (sheet.tables ?? []).map((t) => ({
      name: t.name,
      range: t.range,
      columns: t.columns.map((c) => c.name),
      headers: t.headers !== false,
      totals: !!t.totals,
    }))
    const pivotTables = (sheet.pivotTables ?? []).map((p) => ({
      name: p.name,
      range: p.location.range,
    }))
    const charts = meta.visual.chartsBySheet.get(caseKey(sheet.name)) ?? []
    const formattedTextCells = meta.visual.formattedTextBySheet.get(caseKey(sheet.name)) ?? []

    totalCells += cellCount
    totalFormulas += formulaCount
    totalTables += tables.length
    totalPivots += pivotTables.length
    totalCharts += charts.length

    return {
      name: sheet.name,
      index,
      hidden: sheet.hidden ?? false,
      usedRange,
      rowCount,
      columnCount,
      cellCount,
      formulaCount,
      errorCount,
      mergedRanges: [...(sheet.merges ?? [])],
      tables,
      pivotTables,
      charts: charts.map((c) => ({ ...c, families: [...c.families] })),
      hasAutoFilter: !!sheet.autoFilter,
      ...(sheet.frozen ? { frozen: { ...sheet.frozen } } : {}),
      formattedTextCells: [...formattedTextCells],
    }
  })

  const names: WorkbookDefinedNameSummary[] = (book.names ?? [])
    .filter((n) => !isCarrierName(n))
    .map((n) => ({
      name: n.name,
      ref: n.ref,
      ...(n.scope !== undefined ? { scope: n.scope } : {}),
      ...(n.hidden ? { hidden: true } : {}),
    }))

  return {
    base: meta.base,
    encrypted: meta.encrypted,
    ...(meta.encryption ? { encryption: meta.encryption } : {}),
    ...(book.locale !== undefined ? { locale: book.locale } : {}),
    dateSystem: book.dateSystem ?? 1900,
    sheetCount: sheets.length,
    sheets,
    names,
    totals: {
      cells: totalCells,
      formulas: totalFormulas,
      errors: allErrors.length,
      tables: totalTables,
      pivotTables: totalPivots,
      charts: totalCharts,
      names: names.length,
    },
    errors: allErrors.slice(0, meta.maxErrors),
    errorsTruncated: allErrors.length > meta.maxErrors,
    issues: meta.visual.issues,
    valuesHash: meta.valuesHash,
  }
}

function resolveSheetName(book: Book, sheetRef: string | number | undefined): { name: string; index: number } {
  if (book.sheets.length === 0) {
    throw new AgentError('SHEET_NOT_FOUND', 'Workbook contains no sheets')
  }
  if (sheetRef === undefined) {
    return { name: book.sheets[0].name, index: 0 }
  }
  if (typeof sheetRef === 'number') {
    checkNumber(sheetRef, 'options.sheet', 0, book.sheets.length - 1, true)
    return { name: book.sheets[sheetRef].name, index: sheetRef }
  }
  const name = checkString(sheetRef, 'options.sheet')
  const key = caseKey(name)
  const index = book.sheets.findIndex((s) => caseKey(s.name) === key)
  if (index < 0) {
    throw new AgentError('SHEET_NOT_FOUND', `Sheet ${JSON.stringify(name)} not found`)
  }
  return { name: book.sheets[index].name, index }
}

function resolveRangeBounds(
  rangeArg: string | undefined,
  extent: { rows: number; columns: number },
  maxCells: number,
): { top: number; left: number; bottom: number; right: number; normalized: string } | null {
  let top: number
  let left: number
  let bottom: number
  let right: number

  if (rangeArg === undefined) {
    if (extent.rows === 0 || extent.columns === 0) return null
    top = 1
    left = 1
    bottom = extent.rows
    right = extent.columns
  } else {
    const parsed = parseRange(rangeArg)
    if (!parsed) throw new InputError('options.range', `expected a valid A1 range, got ${JSON.stringify(rangeArg)}`)
    if (parsed.kind === 'columns') {
      if (extent.rows === 0) return null
      top = 1
      bottom = extent.rows
      left = parsed.left
      right = parsed.right
    } else if (parsed.kind === 'rows') {
      if (extent.columns === 0) return null
      top = parsed.top
      bottom = parsed.bottom
      left = 1
      right = extent.columns
    } else {
      top = parsed.top
      left = parsed.left
      bottom = parsed.bottom
      right = parsed.right
    }
  }

  const count = (bottom - top + 1) * (right - left + 1)
  if (count > maxCells) {
    throw new AgentError('RANGE_TOO_LARGE', `Requested range has ${count} cells, exceeding maxCells limit of ${maxCells}`)
  }

  return {
    top,
    left,
    bottom,
    right,
    normalized: rangeAddress({ top, left, bottom, right }),
  }
}

function readRangeFromSession(
  session: Session,
  base: string,
  options: WorkbookSessionReadRangeOptions | undefined,
): WorkbookRangeRead {
  const o = options === undefined ? {} : object(options, 'options', 'range read options')
  const maxCells = o.maxCells === undefined ? DEFAULT_MAX_CELLS : (checkNumber(o.maxCells, 'options.maxCells', 1, MAX_ALLOWED_CELLS, true), o.maxCells as number)
  const includeEmpty = o.includeEmpty === undefined ? false : (checkBoolean(o.includeEmpty, 'options.includeEmpty'), o.includeEmpty as boolean)
  const includeMatrix = o.includeMatrix === undefined ? true : (checkBoolean(o.includeMatrix, 'options.includeMatrix'), o.includeMatrix as boolean)
  const rangeStr = o.range === undefined ? undefined : checkString(o.range, 'options.range')

  const book = session.getBook()
  const { name: sheetName } = resolveSheetName(book, o.sheet as string | number | undefined)
  const extent = session.getUsedRange(sheetName)
  const bounds = resolveRangeBounds(rangeStr, extent, maxCells)

  if (!bounds) {
    return {
      base,
      sheet: sheetName,
      range: null,
      bounds: null,
      rowCount: 0,
      columnCount: 0,
      cells: [],
      ...(includeMatrix ? { rows: [] } : {}),
    }
  }

  const vp = session.getViewport(sheetName, bounds.normalized, { diagnostics: true, maxCells })
  const cells: WorkbookRangeCell[] = []
  const rows: CellValue[][] | undefined = includeMatrix ? [] : undefined

  for (let r = bounds.top; r <= bounds.bottom; r++) {
    const rowValues: CellValue[] | undefined = rows ? [] : undefined
    for (let c = bounds.left; c <= bounds.right; c++) {
      const addr = cellAddress(r, c)
      const vc = vp.cells[addr]
      const value: CellValue = vc ? vc.value : null
      if (rowValues) rowValues.push(value)
      if (!vc && !includeEmpty) continue
      const styleObj = vc?.effectiveStyle !== undefined ? vp.styles[vc.effectiveStyle] : undefined
      const nonEmptyStyle = styleObj && Object.keys(styleObj).length > 0 ? styleObj : undefined
      cells.push({
        cell: addr,
        row: r,
        col: c,
        value,
        type: cellValueType(value),
        ...(vc?.text !== undefined ? { text: vc.text } : {}),
        ...(vc?.formula !== undefined ? { formula: vc.formula } : {}),
        ...(vc?.numberFormat !== undefined ? { numberFormat: vc.numberFormat } : {}),
        ...(nonEmptyStyle ? { style: nonEmptyStyle } : {}),
        ...(vc?.note !== undefined ? { note: vc.note } : {}),
        ...(vc?.link !== undefined ? { link: vc.link } : {}),
        ...(vc?.issue !== undefined ? { issue: vc.issue } : {}),
        ...(vc?.spill !== undefined ? { spill: vc.spill } : {}),
        ...(vc?.spillOf !== undefined ? { spillOf: vc.spillOf } : {}),
      })
    }
    if (rows && rowValues) rows.push(rowValues)
  }

  return {
    base,
    sheet: sheetName,
    range: bounds.normalized,
    bounds: { top: bounds.top, left: bounds.left, bottom: bounds.bottom, right: bounds.right },
    rowCount: bounds.bottom - bounds.top + 1,
    columnCount: bounds.right - bounds.left + 1,
    cells,
    ...(rows ? { rows } : {}),
  }
}

function readRangeCachedOnly(
  book: Book,
  cached: XlsxCached,
  base: string,
  options: ReadWorkbookRangeOptions,
): WorkbookRangeRead {
  const maxCells = options.maxCells ?? DEFAULT_MAX_CELLS
  const includeEmpty = options.includeEmpty ?? false
  const includeMatrix = options.includeMatrix ?? true
  const { name: sheetName, index } = resolveSheetName(book, options.sheet)
  const sheet = book.sheets[index]
  const cachedSheet = cached.sheets[index]

  const extent = sheetCachedExtent(sheet, cachedSheet)
  const bounds = resolveRangeBounds(options.range, extent, maxCells)
  if (!bounds) {
    return {
      base,
      sheet: sheetName,
      range: null,
      bounds: null,
      rowCount: 0,
      columnCount: 0,
      cells: [],
      ...(includeMatrix ? { rows: [] } : {}),
    }
  }

  const layer = layerOf(sheet)
  let formatCode: (fmt: string | number) => string
  try {
    formatCode = formatCodeIn(options.locale ?? book.locale)
  } catch {
    formatCode = enCode
  }

  const cells: WorkbookRangeCell[] = []
  const rows: CellValue[][] | undefined = includeMatrix ? [] : undefined

  for (let r = bounds.top; r <= bounds.bottom; r++) {
    const rowValues: CellValue[] | undefined = rows ? [] : undefined
    for (let c = bounds.left; c <= bounds.right; c++) {
      const addr = cellAddress(r, c)
      const inp = sheet.cells[addr]
      const look = inp ? undefined : layer?.lookAt(r - 1, c - 1)
      const cc = cachedSheet?.cells[addr]
      const rawVal = cc ? cc.value : (inp?.value !== undefined && typeof inp.value !== 'object' ? inp.value : null)
      const value: CellValue = rawVal ?? null
      if (rowValues) rowValues.push(value)
      if (!inp && !look && !cc && !includeEmpty) continue
      const ownStyle = inp?.style ?? look?.style
      const ownFormat = inp?.numberFormat ?? look?.numberFormat
      const styleObj = ownStyle !== undefined ? book.styles?.[ownStyle] : undefined
      const nonEmptyStyle = styleObj && Object.keys(styleObj).length > 0 ? styleObj : undefined
      cells.push({
        cell: addr,
        row: r,
        col: c,
        value,
        type: cellValueType(value),
        ...(inp?.formula !== undefined ? { formula: inp.formula } : {}),
        ...(ownFormat !== undefined ? { numberFormat: formatCode(ownFormat) } : {}),
        ...(nonEmptyStyle ? { style: nonEmptyStyle } : {}),
        ...(inp?.note !== undefined ? { note: inp.note } : {}),
        ...(inp?.link !== undefined ? { link: inp.link } : {}),
        ...(cc?.spill !== undefined ? { spill: cc.spill } : {}),
        ...(cc?.spillOf !== undefined ? { spillOf: cc.spillOf } : {}),
      })
    }
    if (rows && rowValues) rows.push(rowValues)
  }

  return {
    base,
    sheet: sheetName,
    range: bounds.normalized,
    bounds: { top: bounds.top, left: bounds.left, bottom: bounds.bottom, right: bounds.right },
    rowCount: bounds.bottom - bounds.top + 1,
    columnCount: bounds.right - bounds.left + 1,
    cells,
    ...(rows ? { rows } : {}),
  }
}

/** Implementation of `inspectWorkbook`. */
export async function inspectWorkbookImpl(
  input: Uint8Array | ArrayBuffer,
  options?: InspectWorkbookOptions,
): Promise<WorkbookInspection> {
  const o = options === undefined ? {} : object(options, 'options', 'inspection options')
  onlyOptions(o, 'options', ['password', 'locale', 'limits', 'cryptoLimits', 'skipIntegrityCheck', 'clock', 'recalculate', 'maxErrors'])
  checkCommonReadFields(o, 'options')
  const recalculate = o.recalculate === undefined ? true : (checkBoolean(o.recalculate, 'options.recalculate'), o.recalculate as boolean)
  const maxErrors = o.maxErrors === undefined ? DEFAULT_MAX_ERRORS : (checkNumber(o.maxErrors, 'options.maxErrors', 0, 100_000, true), o.maxErrors as number)

  const pkg = await openPackage(input, {
    password: o.password as string | undefined,
    cryptoLimits: o.cryptoLimits as DecryptLimits | undefined,
    skipIntegrityCheck: o.skipIntegrityCheck as boolean | undefined,
  })
  const readOpts = {
    ...(o.locale !== undefined ? { locale: o.locale as string | Locale } : {}),
    ...(o.limits !== undefined ? { limits: o.limits as XlsxLimits } : {}),
  }
  const read = await readXlsx(pkg.plainBytes, Object.keys(readOpts).length ? readOpts : undefined)
  const visual = await collectVisualMetadata(pkg.plainBytes, o.limits as XlsxLimits | undefined, read.issues)

  if (!recalculate) {
    return buildInspection(read.book, read.cached, undefined, {
      base: pkg.base,
      encrypted: pkg.encrypted,
      encryption: pkg.encryption,
      visual,
      maxErrors,
      valuesHash: '',
    })
  }

  const session = createSession(read.book, {
    ...(o.clock !== undefined ? { clock: o.clock as Clock } : {}),
    cached: read.cached,
    undo: { depth: 0 },
  })
  try {
    const res = session.getResult()
    return buildInspection(session.getBook(), res, session, {
      base: pkg.base,
      encrypted: pkg.encrypted,
      encryption: pkg.encryption,
      visual,
      maxErrors,
      valuesHash: res.hash,
    })
  } finally {
    session.close()
  }
}

/** Implementation of `readWorkbookRange`. */
export async function readWorkbookRangeImpl(
  input: Uint8Array | ArrayBuffer,
  options?: ReadWorkbookRangeOptions,
): Promise<WorkbookRangeRead> {
  const o = options === undefined ? {} : object(options, 'options', 'range read options')
  onlyOptions(o, 'options', [
    'sheet', 'range', 'maxCells', 'includeEmpty', 'includeMatrix', 'recalculate',
    'password', 'locale', 'limits', 'cryptoLimits', 'skipIntegrityCheck', 'clock',
  ])
  checkCommonReadFields(o, 'options')
  const recalculate = o.recalculate === undefined ? true : (checkBoolean(o.recalculate, 'options.recalculate'), o.recalculate as boolean)
  if (o.maxCells !== undefined) checkNumber(o.maxCells, 'options.maxCells', 1, MAX_ALLOWED_CELLS, true)
  if (o.includeEmpty !== undefined) checkBoolean(o.includeEmpty, 'options.includeEmpty')
  if (o.includeMatrix !== undefined) checkBoolean(o.includeMatrix, 'options.includeMatrix')
  if (o.range !== undefined) checkString(o.range, 'options.range')

  const pkg = await openPackage(input, {
    password: o.password as string | undefined,
    cryptoLimits: o.cryptoLimits as DecryptLimits | undefined,
    skipIntegrityCheck: o.skipIntegrityCheck as boolean | undefined,
  })
  const readOpts = {
    ...(o.locale !== undefined ? { locale: o.locale as string | Locale } : {}),
    ...(o.limits !== undefined ? { limits: o.limits as XlsxLimits } : {}),
  }
  const read = await readXlsx(pkg.plainBytes, Object.keys(readOpts).length ? readOpts : undefined)

  if (!recalculate) {
    return readRangeCachedOnly(read.book, read.cached, pkg.base, o as ReadWorkbookRangeOptions)
  }

  const session = createSession(read.book, {
    ...(o.clock !== undefined ? { clock: o.clock as Clock } : {}),
    cached: read.cached,
    undo: { depth: 0 },
  })
  try {
    return readRangeFromSession(session, pkg.base, {
      ...(o.sheet !== undefined ? { sheet: o.sheet as string | number } : {}),
      ...(o.range !== undefined ? { range: o.range as string } : {}),
      ...(o.maxCells !== undefined ? { maxCells: o.maxCells as number } : {}),
      ...(o.includeEmpty !== undefined ? { includeEmpty: o.includeEmpty as boolean } : {}),
      ...(o.includeMatrix !== undefined ? { includeMatrix: o.includeMatrix as boolean } : {}),
    })
  } finally {
    session.close()
  }
}

/** Implementation of `createWorkbook`. */
export async function createWorkbookImpl(options?: CreateWorkbookOptions): Promise<WorkbookCreated> {
  const o = options === undefined ? {} : object(options, 'options', 'createWorkbook options')
  onlyOptions(o, 'options', ['sheets', 'names', 'styles', 'operations', 'locale', 'dateSystem', 'clock', 'password', 'savePassword', 'encryption'])
  if (o.locale !== undefined) checkString(o.locale, 'options.locale')
  if (o.dateSystem !== undefined) checkOneOf(o.dateSystem, 'options.dateSystem', [1900, 1904])
  if (o.password !== undefined) checkString(o.password, 'options.password')
  const savePassword = checkSavePasswordField(o.savePassword, 'options.savePassword')
  const encryption = checkEncryptionOptions(o.encryption, 'options.encryption')
  if (o.clock !== undefined) checkClock(o.clock, 'options.clock')
  if (o.names !== undefined) {
    const nameList = array(o.names, 'options.names', 'an array of defined names')
    for (let j = 0; j < nameList.length; j++) {
      const entry = nameList[j]
      if (isObject(entry) && typeof entry.name === 'string' && hasCarrierPrefix(entry.name)) {
        throw new InputError(`options.names[${j}].name`, `reserved internal prefix ${JSON.stringify(CARRIER_PREFIX)}`)
      }
    }
  }

  const sheetInputs: SheetInput[] = []
  const pendingOps: WorkbookPatchOp[] = []

  if (o.sheets === undefined) {
    sheetInputs.push({ name: 'Sheet1', cells: {} })
  } else {
    const list = array(o.sheets, 'options.sheets', 'an array of sheet definitions')
    if (list.length === 0) throw new InputError('options.sheets', 'expected at least one sheet')
    for (let i = 0; i < list.length; i++) {
      const path = `options.sheets[${i}]`
      const s = object(list[i], path, 'a sheet definition')
      onlyKeys(s, path, ['name', 'cells', 'rows', 'interpretFormulas', 'columns', 'rowsLayout', 'merges', 'tables', 'frozen', 'autoFilter', 'tabColor'])
      const name = checkString(s.name, `${path}.name`)
      const cells: Record<string, CellInput> = {}
      const interpretFormulas = s.interpretFormulas === undefined ? false : (checkBoolean(s.interpretFormulas, `${path}.interpretFormulas`), s.interpretFormulas as boolean)
      const givenCells = s.cells !== undefined ? object(s.cells, `${path}.cells`, 'a map of A1 cell addresses to CellInput') : undefined
      const overriddenAddrs = new Set(givenCells ? Object.keys(givenCells).map((k) => k.toUpperCase()) : [])

      if (s.rows !== undefined) {
        const matrix = array(s.rows, `${path}.rows`, 'a 2D array of cell values')
        for (let r = 0; r < matrix.length; r++) {
          const row = array(matrix[r], `${path}.rows[${r}]`, 'an array of cell values')
          for (let c = 0; c < row.length; c++) {
            const addr = cellAddress(r + 1, c + 1)
            const patch = matrixCellToPatch(name, addr, row[c], interpretFormulas, `${path}.rows[${r}][${c}]`)
            // Explicit `cells` entries take precedence over `rows` (including inline style patches).
            if (overriddenAddrs.has(addr)) continue
            const cellInput: CellInput = {}
            if (patch.formula !== undefined && patch.formula !== null) {
              cellInput.formula = patch.formula
            } else if (patch.value !== undefined && patch.value !== null) {
              cellInput.value = patch.value
            }
            if (patch.numberFormat !== undefined && patch.numberFormat !== null) cellInput.numberFormat = patch.numberFormat
            if (typeof patch.style === 'number') cellInput.style = patch.style
            if (patch.note !== undefined && patch.note !== null) cellInput.note = patch.note
            if (patch.link !== undefined && patch.link !== null) cellInput.link = patch.link
            if (Object.keys(cellInput).length > 0) cells[addr] = cellInput
            if (isObject(patch.style)) {
              pendingOps.push({ op: 'formatRange', sheet: name, range: addr, style: patch.style })
            }
          }
        }
      }

      if (givenCells !== undefined) {
        for (const [addr, cell] of Object.entries(givenCells)) {
          cells[addr] = cell as CellInput
        }
      }

      sheetInputs.push({
        name,
        cells,
        ...(s.columns !== undefined ? { columns: s.columns as Record<string, ColumnInput> } : {}),
        ...(s.rowsLayout !== undefined ? { rows: s.rowsLayout as Record<string, RowInput> } : {}),
        ...(s.merges !== undefined ? { merges: s.merges as string[] } : {}),
        ...(s.tables !== undefined ? { tables: s.tables as TableInput[] } : {}),
        ...(s.frozen !== undefined ? { frozen: s.frozen as FrozenPanes } : {}),
        ...(s.autoFilter !== undefined ? { autoFilter: s.autoFilter as AutoFilter } : {}),
        ...(s.tabColor !== undefined ? { tabColor: s.tabColor as Color } : {}),
      })
    }
  }

  const bookInput: BookInput = {
    sheets: sheetInputs,
    ...(o.names !== undefined ? { names: o.names as NameInput[] } : {}),
    ...(o.styles !== undefined ? { styles: o.styles as CellStyle[] } : {}),
    ...(o.locale !== undefined ? { locale: o.locale as string } : {}),
    ...(o.dateSystem !== undefined ? { dateSystem: o.dateSystem as DateSystem } : {}),
  }

  const session = createSession(bookInput, {
    ...(o.clock !== undefined ? { clock: o.clock as Clock } : {}),
    undo: { depth: 0 },
  })
  try {
    if (pendingOps.length > 0) executeWorkbookOperations(session, pendingOps)
    if (o.operations !== undefined) executeWorkbookOperations(session, o.operations)
    const snap = session.getSnapshot()
    const written = await writeXlsx(snap, {
      values: 'require',
      ...(o.locale !== undefined ? { locale: o.locale as string } : {}),
    })
    const finalPassword = savePassword !== undefined ? (savePassword ?? undefined) : (o.password as string | undefined)
    const { data, encrypted } = await maybeEncryptOutput(written.data, finalPassword, encryption)
    const errors = collectErrorsFromResult(snap.result, snap.book)
    return {
      data,
      base: sha256BytesHex(data),
      encrypted,
      sheets: snap.book.sheets.map((s) => s.name),
      valuesHash: snap.result.hash,
      errors,
      issues: written.issues,
    }
  } finally {
    session.close()
  }
}

/** Implementation of `previewWorkbookEdit`. */
export async function previewWorkbookEditImpl(
  input: Uint8Array | ArrayBuffer,
  operations: WorkbookPatchOp[],
  options?: PreviewWorkbookEditOptions,
): Promise<WorkbookEditPreview> {
  const o = options === undefined ? {} : object(options, 'options', 'preview options')
  onlyOptions(o, 'options', ['base', 'password', 'locale', 'limits', 'cryptoLimits', 'skipIntegrityCheck', 'clock', 'maxChanges', 'checkKeepWrite'])
  checkCommonReadFields(o, 'options')
  const expectedBase = checkBaseOption(o.base, 'options.base')
  const maxChanges = o.maxChanges === undefined ? DEFAULT_MAX_CHANGES : (checkNumber(o.maxChanges, 'options.maxChanges', 0, 100_000, true), o.maxChanges as number)
  const checkKeepWrite = o.checkKeepWrite === undefined ? true : (checkBoolean(o.checkKeepWrite, 'options.checkKeepWrite'), o.checkKeepWrite as boolean)

  const pkg = await openPackage(input, {
    base: expectedBase,
    password: o.password as string | undefined,
    cryptoLimits: o.cryptoLimits as DecryptLimits | undefined,
    skipIntegrityCheck: o.skipIntegrityCheck as boolean | undefined,
  })
  const readOpts = {
    ...(o.locale !== undefined ? { locale: o.locale as string | Locale } : {}),
    ...(o.limits !== undefined ? { limits: o.limits as XlsxLimits } : {}),
  }
  const read = await openKept(pkg.plainBytes, Object.keys(readOpts).length ? readOpts : undefined)
  const session = createSession(read.book, {
    ...(o.clock !== undefined ? { clock: o.clock as Clock } : {}),
    cached: read.cached,
    undo: { depth: 0 },
  })
  try {
    const beforeSnap = session.getSnapshot()
    const errorsBefore = collectErrorsFromResult(beforeSnap.result, beforeSnap.book)
    const trace = executeWorkbookOperations(session, operations)
    const afterSnap = session.getSnapshot()
    if (checkKeepWrite) {
      await writeKept(pkg.plainBytes, afterSnap, {
        ...(o.locale !== undefined ? { locale: o.locale as string | Locale } : {}),
        ...(o.limits !== undefined ? { limits: o.limits as XlsxLimits } : {}),
        values: 'require',
        writeValues: true,
      })
    }
    const errorsAfter = collectErrorsFromResult(afterSnap.result, afterSnap.book)
    const { newErrors, resolvedErrors } = diffErrorSets(errorsBefore, errorsAfter)
    const diff = diffComputeSnapshots(beforeSnap.book, beforeSnap.result, afterSnap.book, afterSnap.result, maxChanges)
    return {
      base: pkg.base,
      operationsApplied: trace.operationsApplied,
      sheetsBefore: beforeSnap.book.sheets.map((s) => s.name),
      sheetsAfter: afterSnap.book.sheets.map((s) => s.name),
      changedCells: diff.changedCells,
      totalCellChanges: diff.totalCellChanges,
      truncated: diff.truncated,
      recalculated: true,
      valuesHashBefore: beforeSnap.result.hash,
      valuesHashAfter: afterSnap.result.hash,
      errorsBefore,
      errorsAfter,
      newErrors,
      resolvedErrors,
      layoutChanged: trace.layoutChanged,
      structureChanges: trace.structureChanges,
    }
  } finally {
    session.close()
  }
}

/** Implementation of `editWorkbook`. */
export async function editWorkbookImpl(
  input: Uint8Array | ArrayBuffer,
  operations: WorkbookPatchOp[],
  options?: EditWorkbookOptions,
): Promise<WorkbookEditResult> {
  const o = options === undefined ? {} : object(options, 'options', 'editWorkbook options')
  onlyOptions(o, 'options', [
    'base', 'password', 'savePassword', 'encryption', 'writeValues', 'prefixes',
    'locale', 'limits', 'cryptoLimits', 'skipIntegrityCheck', 'clock', 'maxChanges',
  ])
  checkCommonReadFields(o, 'options')
  const expectedBase = checkBaseOption(o.base, 'options.base')
  const savePassword = checkSavePasswordField(o.savePassword, 'options.savePassword')
  const encryption = checkEncryptionOptions(o.encryption, 'options.encryption')
  const maxChanges = o.maxChanges === undefined ? DEFAULT_MAX_CHANGES : (checkNumber(o.maxChanges, 'options.maxChanges', 0, 100_000, true), o.maxChanges as number)
  const writeValues = o.writeValues === undefined ? true : (checkBoolean(o.writeValues, 'options.writeValues'), o.writeValues as boolean)
  if (o.prefixes !== undefined) checkOneOf(o.prefixes, 'options.prefixes', ['keep', 'repair'])

  const pkg = await openPackage(input, {
    base: expectedBase,
    password: o.password as string | undefined,
    cryptoLimits: o.cryptoLimits as DecryptLimits | undefined,
    skipIntegrityCheck: o.skipIntegrityCheck as boolean | undefined,
  })
  const readOpts = {
    ...(o.locale !== undefined ? { locale: o.locale as string | Locale } : {}),
    ...(o.limits !== undefined ? { limits: o.limits as XlsxLimits } : {}),
  }
  const read = await openKept(pkg.plainBytes, Object.keys(readOpts).length ? readOpts : undefined)
  const session = createSession(read.book, {
    ...(o.clock !== undefined ? { clock: o.clock as Clock } : {}),
    cached: read.cached,
    undo: { depth: 0 },
  })
  try {
    const beforeSnap = session.getSnapshot()
    const errorsBefore = collectErrorsFromResult(beforeSnap.result, beforeSnap.book)
    const trace = executeWorkbookOperations(session, operations)
    const afterSnap = session.getSnapshot()
    const written = await writeKept(pkg.plainBytes, afterSnap, {
      ...(o.locale !== undefined ? { locale: o.locale as string | Locale } : {}),
      ...(o.limits !== undefined ? { limits: o.limits as XlsxLimits } : {}),
      values: 'require',
      writeValues,
      ...(o.prefixes !== undefined ? { prefixes: o.prefixes as 'keep' | 'repair' } : {}),
    })
    const outPassword = resolveSavePassword(savePassword, pkg.encrypted, o.password as string | undefined)
    const { data, encrypted } = await maybeEncryptOutput(written.data, outPassword, encryption)
    const errorsAfter = collectErrorsFromResult(afterSnap.result, afterSnap.book)
    const { newErrors, resolvedErrors } = diffErrorSets(errorsBefore, errorsAfter)
    const diff = diffComputeSnapshots(beforeSnap.book, beforeSnap.result, afterSnap.book, afterSnap.result, maxChanges)
    return {
      data,
      beforeBase: pkg.base,
      base: sha256BytesHex(data),
      encrypted,
      operationsApplied: trace.operationsApplied,
      sheetsBefore: beforeSnap.book.sheets.map((s) => s.name),
      sheetsAfter: afterSnap.book.sheets.map((s) => s.name),
      changedCells: diff.changedCells,
      totalCellChanges: diff.totalCellChanges,
      truncated: diff.truncated,
      valuesHashBefore: beforeSnap.result.hash,
      valuesHashAfter: afterSnap.result.hash,
      errorsBefore,
      errorsAfter,
      newErrors,
      resolvedErrors,
      layoutChanged: trace.layoutChanged,
      structureChanges: trace.structureChanges,
      issues: written.issues,
    }
  } finally {
    session.close()
  }
}

/** Implementation of `verifyWorkbookEdit`. */
export async function verifyWorkbookEditImpl(
  before: Uint8Array | ArrayBuffer,
  after: Uint8Array | ArrayBuffer,
  options?: VerifyWorkbookEditOptions,
): Promise<WorkbookEditVerification> {
  const o = options === undefined ? {} : object(options, 'options', 'verification options')
  onlyOptions(o, 'options', [
    'password', 'beforePassword', 'afterPassword',
    'expectedBeforeBase', 'expectedAfterBase',
    'failOnNewErrors', 'verifyCachedValues',
    'locale', 'limits', 'cryptoLimits', 'skipIntegrityCheck', 'clock', 'maxChanges',
  ])
  checkCommonReadFields(o, 'options')
  if (o.beforePassword !== undefined) checkString(o.beforePassword, 'options.beforePassword')
  const afterPasswordOpt = checkSavePasswordField(o.afterPassword, 'options.afterPassword')
  const expectedBeforeBase = checkBaseOption(o.expectedBeforeBase, 'options.expectedBeforeBase')
  const expectedAfterBase = checkBaseOption(o.expectedAfterBase, 'options.expectedAfterBase')
  const failOnNewErrors = o.failOnNewErrors === undefined ? true : (checkBoolean(o.failOnNewErrors, 'options.failOnNewErrors'), o.failOnNewErrors as boolean)
  const verifyCachedValues = o.verifyCachedValues === undefined ? true : (checkBoolean(o.verifyCachedValues, 'options.verifyCachedValues'), o.verifyCachedValues as boolean)
  const maxChanges = o.maxChanges === undefined ? DEFAULT_MAX_CHANGES : (checkNumber(o.maxChanges, 'options.maxChanges', 0, 100_000, true), o.maxChanges as number)

  // Validate byte-buffer arguments up front so invalid types still throw InputError before corrupt-after handling.
  const beforeBytes = new Uint8Array(fileBytes(before))
  const afterBytes = new Uint8Array(fileBytes(after))

  const beforePassword = (o.beforePassword ?? o.password) as string | undefined
  const afterPassword = afterPasswordOpt === null ? undefined : (afterPasswordOpt ?? (o.password as string | undefined))

  const beforeBase = sha256BytesHex(beforeBytes)
  const afterBase = sha256BytesHex(afterBytes)
  const beforeEncrypted = isEncryptedWorkbook(beforeBytes)
  const afterEncrypted = isEncryptedWorkbook(afterBytes)
  const readOpts = {
    ...(o.locale !== undefined ? { locale: o.locale as string | Locale } : {}),
    ...(o.limits !== undefined ? { limits: o.limits as XlsxLimits } : {}),
  }
  const findings: WorkbookVerificationFinding[] = []
  if (expectedBeforeBase !== undefined && expectedBeforeBase !== beforeBase) {
    findings.push({
      severity: 'error',
      code: 'BEFORE_BASE_MISMATCH',
      message: `Before workbook hash mismatch: expected ${expectedBeforeBase}, got ${beforeBase}`,
    })
  }
  if (expectedAfterBase !== undefined && expectedAfterBase !== afterBase) {
    findings.push({
      severity: 'error',
      code: 'AFTER_BASE_MISMATCH',
      message: `After workbook hash mismatch: expected ${expectedAfterBase}, got ${afterBase}`,
    })
  }

  const expectAfterEncrypted =
    typeof afterPasswordOpt === 'string' ||
    (afterPasswordOpt === undefined && beforeEncrypted)
  if (expectAfterEncrypted && !afterEncrypted) {
    findings.push({
      severity: 'error',
      code: 'ENCRYPTION_LOST',
      message: 'Expected after workbook to be encrypted, but it is unencrypted',
    })
  }

  const sharedClock: Clock = (o.clock as Clock | undefined) ?? currentClock()
  async function readSide(bytes: Uint8Array, password: string | undefined, code: string) {
    try {
      const pkg = await openPackage(bytes, {
        password,
        cryptoLimits: o.cryptoLimits as DecryptLimits | undefined,
        skipIntegrityCheck: o.skipIntegrityCheck as boolean | undefined,
      })
      const read = await readXlsx(pkg.plainBytes, Object.keys(readOpts).length ? readOpts : undefined)
      const result = compute(read.book, { clock: sharedClock, cached: read.cached })
      const errors = collectErrorsFromResult(result, read.book)
      return { read, result, errors, sheets: read.book.sheets.map(sheet => sheet.name) }
    } catch (error) {
      findings.push({ severity: 'error', code, message: error instanceof Error ? error.message : String(error) })
      return undefined
    }
  }

  const beforeSide = await readSide(beforeBytes, beforePassword, 'BEFORE_READ_FAILED')
  const afterSide = await readSide(afterBytes, afterPassword, 'AFTER_READ_FAILED')
  if (!beforeSide || !afterSide) {
    return {
      ok: false,
      beforeBase,
      afterBase,
      baseChanged: beforeBase !== afterBase,
      beforeEncrypted,
      afterEncrypted,
      sheetsBefore: beforeSide?.sheets ?? [],
      sheetsAfter: afterSide?.sheets ?? [],
      addedSheets: [],
      removedSheets: [],
      changedCells: [],
      totalCellChanges: 0,
      truncated: false,
      valuesHashBefore: beforeSide?.result.hash ?? '',
      valuesHashAfter: afterSide?.result.hash ?? '',
      errorsBefore: beforeSide?.errors ?? [],
      errorsAfter: afterSide?.errors ?? [],
      newErrors: [],
      resolvedErrors: [],
      cachedMismatches: [],
      findings,
      issues: afterSide?.read.issues ?? [],
    }
  }

  const { read: beforeRead, result: beforeResult, errors: errorsBefore, sheets: sheetsBefore } = beforeSide
  const { read: afterRead, result: afterResult, errors: errorsAfter, sheets: sheetsAfter } = afterSide
  const { newErrors, resolvedErrors } = diffErrorSets(errorsBefore, errorsAfter)

  if (newErrors.length > 0) {
    for (const err of newErrors) {
      findings.push({
        severity: failOnNewErrors ? 'error' : 'warning',
        code: 'NEW_FORMULA_ERROR',
        message: `New formula error #${err.error} at ${err.sheet}!${err.cell}`,
        sheet: err.sheet,
        cell: err.cell,
      })
    }
  }

  const cachedMismatches: WorkbookCachedMismatch[] = []
  const mismatchDetails: string[] = []
  for (let i = 0; i < afterRead.book.sheets.length; i++) {
    const bookSheet = afterRead.book.sheets[i]
    const cachedSheet = afterRead.cached.sheets[i]
    const computedSheet = afterResult.sheets[i]
    const addrs = [...new Set<string>([
      ...Object.keys(bookSheet.cells),
      ...Object.keys(computedSheet?.cells ?? {}),
      ...Object.keys(cachedSheet?.cells ?? {}),
    ])].sort(compareA1)

    for (const addr of addrs) {
      const cellInput = bookSheet.cells[addr]
      const computedCell: CellResult | undefined = computedSheet?.cells[addr]
      const cachedCell = cachedSheet?.cells[addr]
      const cachedVal = cachedCell?.value

      if (cellInput?.formula !== undefined) {
        if (!computedCell) continue
        const valueMismatch = cachedVal === undefined || !sameValue(cachedVal, computedCell.value)
        const spillMismatch = cachedCell?.spill !== computedCell.spill
        if (valueMismatch || spillMismatch) {
          cachedMismatches.push({
            sheet: bookSheet.name,
            cell: addr,
            cached: cachedVal,
            computed: computedCell.value,
          })
          mismatchDetails.push(
            spillMismatch && !valueMismatch
              ? `Cached spill range mismatch at ${bookSheet.name}!${addr} (cached ${cachedCell?.spill ?? 'none'}, computed ${computedCell.spill ?? 'none'})`
              : `Cached formula value mismatch at ${bookSheet.name}!${addr}`,
          )
        }
      } else if (computedCell?.spillOf !== undefined) {
        const valueMismatch = cachedVal === undefined || !sameValue(cachedVal, computedCell.value)
        const ownerMismatch = cachedCell?.spillOf !== computedCell.spillOf
        if (valueMismatch || ownerMismatch) {
          cachedMismatches.push({
            sheet: bookSheet.name,
            cell: addr,
            cached: cachedVal,
            computed: computedCell.value,
          })
          mismatchDetails.push(`Cached spilled cell mismatch at ${bookSheet.name}!${addr}`)
        }
      } else if (cachedCell?.spillOf !== undefined) {
        // Orphan cached spilled cell no longer backed by an active spill.
        cachedMismatches.push({
          sheet: bookSheet.name,
          cell: addr,
          cached: cachedVal,
          computed: computedCell?.value ?? null,
        })
        mismatchDetails.push(`Orphan cached spilled cell at ${bookSheet.name}!${addr}`)
      }
    }
  }

  for (let i = 0; i < cachedMismatches.length; i++) {
    const m = cachedMismatches[i]
    findings.push({
      severity: verifyCachedValues ? 'error' : 'warning',
      code: 'CACHED_VALUE_MISMATCH',
      message: mismatchDetails[i],
      sheet: m.sheet,
      cell: m.cell,
    })
  }

  const beforeKeySet = new Set(sheetsBefore.map(caseKey))
  const afterKeySet = new Set(sheetsAfter.map(caseKey))
  const addedSheets = sheetsAfter.filter((name) => !beforeKeySet.has(caseKey(name)))
  const removedSheets = sheetsBefore.filter((name) => !afterKeySet.has(caseKey(name)))

  const diff = diffComputeSnapshots(beforeRead.book, beforeResult, afterRead.book, afterResult, maxChanges)

  return {
    ok: findings.every((f) => f.severity !== 'error'),
    beforeBase,
    afterBase,
    baseChanged: beforeBase !== afterBase,
    beforeEncrypted,
    afterEncrypted,
    sheetsBefore,
    sheetsAfter,
    addedSheets,
    removedSheets,
    changedCells: diff.changedCells,
    totalCellChanges: diff.totalCellChanges,
    truncated: diff.truncated,
    valuesHashBefore: beforeResult.hash,
    valuesHashAfter: afterResult.hash,
    errorsBefore,
    errorsAfter,
    newErrors,
    resolvedErrors,
    cachedMismatches,
    findings,
    issues: afterRead.issues,
  }
}

interface SessionFrame {
  book: Book
  clock: Clock
  stateId: number
  visual: KeptVisualMetadata
}

/** Implementation of `openWorkbookSession`. */
export async function openWorkbookSessionImpl(
  input: Uint8Array | ArrayBuffer,
  options?: OpenWorkbookSessionOptions,
): Promise<WorkbookSession> {
  const o = options === undefined ? {} : object(options, 'options', 'session options')
  onlyOptions(o, 'options', ['base', 'password', 'locale', 'limits', 'cryptoLimits', 'skipIntegrityCheck', 'clock', 'maxUndo'])
  checkCommonReadFields(o, 'options')
  const expectedBase = checkBaseOption(o.base, 'options.base')
  const maxUndo = o.maxUndo === undefined ? DEFAULT_MAX_UNDO : (checkNumber(o.maxUndo, 'options.maxUndo', 0, 1_000, true), o.maxUndo as number)

  const openPassword = o.password as string | undefined
  const openLocale = o.locale as string | Locale | undefined
  const openLimits = o.limits as XlsxLimits | undefined
  const openCryptoLimits = o.cryptoLimits as DecryptLimits | undefined

  const pkg = await openPackage(input, {
    base: expectedBase,
    password: openPassword,
    cryptoLimits: openCryptoLimits,
    skipIntegrityCheck: o.skipIntegrityCheck as boolean | undefined,
  })
  const readOpts = {
    ...(openLocale !== undefined ? { locale: openLocale } : {}),
    ...(openLimits !== undefined ? { limits: openLimits } : {}),
  }
  const read = await openKept(pkg.plainBytes, Object.keys(readOpts).length ? readOpts : undefined)
  let visual = await collectVisualMetadata(pkg.plainBytes, openLimits, read.issues)

  const createInnerSession = (book: Book, clock?: Clock): Session =>
    createSession(book, {
      ...(clock !== undefined ? { clock } : {}),
      cached: read.cached,
      undo: { depth: 0 },
    })

  let inner: Session = createInnerSession(read.book, o.clock as Clock | undefined)

  let currentBase = pkg.base
  let currentEncrypted = pkg.encrypted
  let currentEncryption = pkg.encryption
  let currentPassword = openPassword
  let revision = 0
  let nextStateId = 1
  let currentStateId = 0
  let savedStateId = 0
  let closed = false
  const undoStack: SessionFrame[] = []
  const redoStack: SessionFrame[] = []

  const ensureOpen = () => {
    if (closed) throw new AgentError('SESSION_CLOSED', 'Workbook session is closed')
  }

  const sessionApi: WorkbookSession = {
    get base() {
      return currentBase
    },
    get revision() {
      return revision
    },
    get dirty() {
      return currentStateId !== savedStateId
    },
    get encrypted() {
      return currentEncrypted
    },
    get closed() {
      return closed
    },
    get history(): SessionHistory {
      return { undo: undoStack.length, redo: redoStack.length }
    },

    inspect(inspectOptions?: WorkbookSessionInspectOptions): WorkbookInspection {
      ensureOpen()
      const io = inspectOptions === undefined ? {} : object(inspectOptions, 'options', 'session inspect options')
      onlyOptions(io, 'options', ['maxErrors'])
      const maxErrors = io.maxErrors === undefined ? DEFAULT_MAX_ERRORS : (checkNumber(io.maxErrors, 'options.maxErrors', 0, 100_000, true), io.maxErrors as number)
      const res = inner.getResult()
      return buildInspection(inner.getBook(), res, inner, {
        base: currentBase,
        encrypted: currentEncrypted,
        encryption: currentEncryption,
        visual,
        maxErrors,
        valuesHash: res.hash,
      })
    },

    search(query: SearchWorkbookQuery) {
      ensureOpen()
      return searchInSession(currentBase, inner, query, revision)
    },

    readRange(rangeOptions?: WorkbookSessionReadRangeOptions): WorkbookRangeRead {
      ensureOpen()
      if (rangeOptions !== undefined) {
        const ro = object(rangeOptions, 'options', 'session readRange options')
        onlyOptions(ro, 'options', ['sheet', 'range', 'maxCells', 'includeEmpty', 'includeMatrix'])
      }
      return readRangeFromSession(inner, currentBase, rangeOptions)
    },

    preview(operations: WorkbookPatchOp[], applyOptions?: WorkbookSessionApplyOptions): WorkbookEditPreview {
      ensureOpen()
      const ao = applyOptions === undefined ? {} : object(applyOptions, 'options', 'preview options')
      onlyOptions(ao, 'options', ['base', 'maxChanges'])
      assertBaseMatches(currentBase, checkBaseOption(ao.base, 'options.base'))
      const maxChanges = ao.maxChanges === undefined ? DEFAULT_MAX_CHANGES : (checkNumber(ao.maxChanges, 'options.maxChanges', 0, 100_000, true), ao.maxChanges as number)

      const beforeSnap = inner.getSnapshot()
      const trial = createInnerSession(beforeSnap.book, inner.clock)
      try {
        const errorsBefore = collectErrorsFromResult(beforeSnap.result, beforeSnap.book)
        const trace = executeWorkbookOperations(trial, operations)
        const afterSnap = trial.getSnapshot()
        const errorsAfter = collectErrorsFromResult(afterSnap.result, afterSnap.book)
        const { newErrors, resolvedErrors } = diffErrorSets(errorsBefore, errorsAfter)
        const diff = diffComputeSnapshots(beforeSnap.book, beforeSnap.result, afterSnap.book, afterSnap.result, maxChanges)
        return {
          base: currentBase,
          operationsApplied: trace.operationsApplied,
          sheetsBefore: beforeSnap.book.sheets.map((s) => s.name),
          sheetsAfter: afterSnap.book.sheets.map((s) => s.name),
          changedCells: diff.changedCells,
          totalCellChanges: diff.totalCellChanges,
          truncated: diff.truncated,
          recalculated: true,
          valuesHashBefore: beforeSnap.result.hash,
          valuesHashAfter: afterSnap.result.hash,
          errorsBefore,
          errorsAfter,
          newErrors,
          resolvedErrors,
          layoutChanged: trace.layoutChanged,
          structureChanges: trace.structureChanges,
        }
      } finally {
        trial.close()
      }
    },

    apply(operations: WorkbookPatchOp[], applyOptions?: WorkbookSessionApplyOptions): WorkbookSessionApplyResult {
      ensureOpen()
      const ao = applyOptions === undefined ? {} : object(applyOptions, 'options', 'apply options')
      onlyOptions(ao, 'options', ['base', 'maxChanges'])
      assertBaseMatches(currentBase, checkBaseOption(ao.base, 'options.base'))
      const maxChanges = ao.maxChanges === undefined ? DEFAULT_MAX_CHANGES : (checkNumber(ao.maxChanges, 'options.maxChanges', 0, 100_000, true), ao.maxChanges as number)
      const ops = array(operations, 'operations', 'an array of workbook patch operations')

      const beforeSnap: BookSnapshot = inner.getSnapshot()
      const errorsBefore = collectErrorsFromResult(beforeSnap.result, beforeSnap.book)
      if (ops.length === 0) {
        const sheetNamesBefore = beforeSnap.book.sheets.map((s) => s.name)
        return {
          base: currentBase,
          revision,
          history: { undo: undoStack.length, redo: redoStack.length },
          operationsApplied: 0,
          sheetsBefore: sheetNamesBefore,
          sheetsAfter: sheetNamesBefore,
          changedCells: [],
          totalCellChanges: 0,
          truncated: false,
          recalculated: false,
          valuesHashBefore: beforeSnap.result.hash,
          valuesHashAfter: beforeSnap.result.hash,
          errorsBefore,
          errorsAfter: errorsBefore,
          newErrors: [],
          resolvedErrors: [],
          layoutChanged: [],
          structureChanges: [],
        }
      }

      const beforeFrame: SessionFrame = {
        book: beforeSnap.book,
        clock: inner.clock,
        stateId: currentStateId,
        visual: cloneVisualMetadata(visual),
      }

      let trace: ReturnType<typeof executeWorkbookOperations>
      try {
        trace = executeWorkbookOperations(inner, ops)
      } catch (err) {
        // Atomic rollback: restore pre-batch workbook snapshot so no partial edits or stack mutations leak.
        const prev = inner
        inner = createInnerSession(beforeFrame.book, beforeFrame.clock)
        prev.close()
        throw err
      }

      applySheetEventsToVisual(visual, trace.sheetEvents)
      if (maxUndo > 0) {
        undoStack.push(beforeFrame)
        while (undoStack.length > maxUndo) undoStack.shift()
      }
      redoStack.length = 0
      currentStateId = nextStateId++
      revision++

      const afterSnap = inner.getSnapshot()
      const errorsAfter = collectErrorsFromResult(afterSnap.result, afterSnap.book)
      const { newErrors, resolvedErrors } = diffErrorSets(errorsBefore, errorsAfter)
      const diff = diffComputeSnapshots(beforeSnap.book, beforeSnap.result, afterSnap.book, afterSnap.result, maxChanges)

      return {
        base: currentBase,
        revision,
        history: { undo: undoStack.length, redo: redoStack.length },
        operationsApplied: trace.operationsApplied,
        sheetsBefore: beforeSnap.book.sheets.map((s) => s.name),
        sheetsAfter: afterSnap.book.sheets.map((s) => s.name),
        changedCells: diff.changedCells,
        totalCellChanges: diff.totalCellChanges,
        truncated: diff.truncated,
        recalculated: true,
        valuesHashBefore: beforeSnap.result.hash,
        valuesHashAfter: afterSnap.result.hash,
        errorsBefore,
        errorsAfter,
        newErrors,
        resolvedErrors,
        layoutChanged: trace.layoutChanged,
        structureChanges: trace.structureChanges,
      }
    },

    undo(): WorkbookSessionUndoResult | null {
      ensureOpen()
      if (undoStack.length === 0) return null
      const prev = undoStack[undoStack.length - 1]
      const currentFrame: SessionFrame = {
        book: inner.getSnapshot().book,
        clock: inner.clock,
        stateId: currentStateId,
        visual: cloneVisualMetadata(visual),
      }
      const nextInner = createInnerSession(prev.book, prev.clock)
      let snap: BookSnapshot
      let errors: WorkbookCellError[]
      try {
        snap = nextInner.getSnapshot()
        errors = collectErrorsFromResult(snap.result, snap.book)
      } catch (err) {
        nextInner.close()
        throw err
      }
      const oldInner = inner
      inner = nextInner
      oldInner.close()
      undoStack.pop()
      redoStack.push(currentFrame)
      currentStateId = prev.stateId
      visual = cloneVisualMetadata(prev.visual)
      revision++
      return {
        revision,
        history: { undo: undoStack.length, redo: redoStack.length },
        valuesHash: snap.result.hash,
        sheets: snap.book.sheets.map((s) => s.name),
        errors,
      }
    },

    redo(): WorkbookSessionUndoResult | null {
      ensureOpen()
      if (redoStack.length === 0) return null
      const next = redoStack[redoStack.length - 1]
      const currentFrame: SessionFrame = {
        book: inner.getSnapshot().book,
        clock: inner.clock,
        stateId: currentStateId,
        visual: cloneVisualMetadata(visual),
      }
      const nextInner = createInnerSession(next.book, next.clock)
      let snap: BookSnapshot
      let errors: WorkbookCellError[]
      try {
        snap = nextInner.getSnapshot()
        errors = collectErrorsFromResult(snap.result, snap.book)
      } catch (err) {
        nextInner.close()
        throw err
      }
      const oldInner = inner
      inner = nextInner
      oldInner.close()
      redoStack.pop()
      if (maxUndo > 0) {
        undoStack.push(currentFrame)
        while (undoStack.length > maxUndo) undoStack.shift()
      }
      currentStateId = next.stateId
      visual = cloneVisualMetadata(next.visual)
      revision++
      return {
        revision,
        history: { undo: undoStack.length, redo: redoStack.length },
        valuesHash: snap.result.hash,
        sheets: snap.book.sheets.map((s) => s.name),
        errors,
      }
    },

    async save(saveOptions?: WorkbookSessionSaveOptions): Promise<WorkbookSessionSaveResult> {
      ensureOpen()
      const so = saveOptions === undefined ? {} : object(saveOptions, 'options', 'session save options')
      onlyOptions(so, 'options', ['savePassword', 'encryption', 'writeValues', 'prefixes', 'locale', 'persist', 'commitState'])
      if (so.commitState !== undefined) checkBoolean(so.commitState, 'options.commitState')
      const commitState = so.commitState !== false
      const persist = saveOptions?.persist
      if (persist !== undefined && typeof persist !== 'function') throw new InputError('options.persist', 'expected a function')
      const savePassword = checkSavePasswordField(so.savePassword, 'options.savePassword')
      const encryption = checkEncryptionOptions(so.encryption, 'options.encryption')
      const writeValues = so.writeValues === undefined ? true : (checkBoolean(so.writeValues, 'options.writeValues'), so.writeValues as boolean)
      if (so.prefixes !== undefined) checkOneOf(so.prefixes, 'options.prefixes', ['keep', 'repair'])
      if (so.locale !== undefined) optionalLocale(so.locale, 'options.locale')

      const savedAtStateId = currentStateId
      const savedAtRevision = revision
      const snap = inner.getSnapshot()
      const errors = collectErrorsFromResult(snap.result, snap.book)
      const written = await writeKept(pkg.plainBytes, snap, {
        ...(so.locale !== undefined ? { locale: so.locale as string | Locale } : openLocale !== undefined ? { locale: openLocale } : {}),
        ...(openLimits !== undefined ? { limits: openLimits } : {}),
        values: 'require',
        writeValues,
        ...(so.prefixes !== undefined ? { prefixes: so.prefixes as 'keep' | 'repair' } : {}),
      })
      const outPassword = resolveSavePassword(savePassword, currentEncrypted, currentPassword)
      const { data, encrypted } = await maybeEncryptOutput(written.data, outPassword, encryption)
      const afterBase = sha256BytesHex(data)
      const nextEncryption = encrypted ? inspectWorkbookEncryption(data, openCryptoLimits) : undefined
      ensureOpen()
      const beforeBase = currentBase
      if (persist) await persist(data)
      ensureOpen()
      if (commitState) {
        currentBase = afterBase
        currentEncrypted = encrypted
        currentPassword = outPassword
        currentEncryption = nextEncryption
        savedStateId = savedAtStateId
      }
      return {
        data,
        beforeBase,
        base: afterBase,
        encrypted,
        revision: savedAtRevision,
        valuesHash: snap.result.hash,
        errors,
        issues: written.issues,
      }
    },

    close(): void {
      if (closed) return
      closed = true
      undoStack.length = 0
      redoStack.length = 0
      inner.close()
    },
  }

  return strictMethods(sessionApi)
}
