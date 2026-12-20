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
import { cellAddress, parseRange, rangeAddress } from './a1.js'
import { caseKey } from './collate.js'
import type { DateSystem } from './dates.js'
import { compute, createSession, sameValue } from './index.js'
import { InputError } from './input-error.js'
import { array, checkBoolean, checkNumber, checkOneOf, checkString, isObject, object, onlyKeys, onlyOptions } from './input/basic.js'
import type { Locale } from './locale/types.js'
import { strictMethods } from './strict-args.js'
import { readXlsxCharts } from './xlsx-charts.js'
import { decryptWorkbook, encryptWorkbook, inspectWorkbookEncryption, isEncryptedWorkbook, type DecryptLimits, type EncryptOptions, type EncryptionSummary } from './xlsx-crypto.js'
import { inspectKept, openKept, writeKept } from './xlsx-keep.js'
import { readXlsx, writeXlsx } from './xlsx.js'
import { fileBytes } from './xlsx/read/book.js'
import type { XlsxCached, XlsxIssue, XlsxLimits } from './xlsx/types.js'
import { sha256BytesHex } from './agent-hash.js'
import {
  AgentError,
  executeWorkbookOperations,
  isCarrierName,
  matrixCellToPatch,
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
  /** Password for `after` (overrides `password`). */
  afterPassword?: string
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

function checkCommonReadFields(o: Record<string, unknown>, path: string): void {
  if (o.password !== undefined) checkString(o.password, `${path}.password`)
  if (o.skipIntegrityCheck !== undefined) checkBoolean(o.skipIntegrityCheck, `${path}.skipIntegrityCheck`)
  if (o.clock !== undefined) {
    const c = object(o.clock, `${path}.clock`, 'a { now, seed } clock object')
    onlyKeys(c, `${path}.clock`, ['now', 'seed'])
    checkString(c.now, `${path}.clock.now`)
    checkNumber(c.seed, `${path}.clock.seed`, Number.MIN_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)
  }
}

function checkSavePasswordField(v: unknown, path: string): string | null | undefined {
  if (v === undefined || v === null) return v
  return checkString(v, path)
}

function checkEncryptionOptions(v: unknown, path: string): WorkbookEncryptionOptions | undefined {
  if (v === undefined) return undefined
  const o = object(v, path, 'encryption options such as { keyBits: 256, spinCount: 100000 }')
  onlyKeys(o, path, ['scheme', 'keyBits', 'hashAlgorithm', 'spinCount'])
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
  const rawBytes = fileBytes(input)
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
  if (password === undefined) return { data: plainBytes, encrypted: false }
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

function collectErrorsFromResult(
  result: ComputeResult | XlsxCached,
  book: Book,
  session?: Session,
): WorkbookCellError[] {
  const out: WorkbookCellError[] = []
  for (let i = 0; i < result.sheets.length; i++) {
    const resSheet = result.sheets[i]
    const bookSheet = book.sheets[i]
    const cells = Object.entries(resSheet.cells)
    for (const [addr, cell] of cells) {
      if (!isErrorValue(cell.value)) continue
      const formula = 'formula' in cell && typeof cell.formula === 'string'
        ? cell.formula
        : bookSheet?.cells[addr]?.formula
      const issue = session ? session.getCellIssue(resSheet.name, addr) : null
      out.push({
        sheet: resSheet.name,
        cell: addr,
        error: cell.value.error,
        ...(formula !== undefined ? { formula } : {}),
        ...(issue?.reason ? { message: issue.reason } : {}),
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
    const addrs = new Set<string>([
      ...Object.keys(b?.result.cells ?? {}),
      ...Object.keys(a?.result.cells ?? {}),
      ...Object.keys(b?.book.cells ?? {}),
      ...Object.keys(a?.book.cells ?? {}),
    ])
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
  const allErrors = collectErrorsFromResult(result, book, session)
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
      for (const addr of new Set([...Object.keys(sheet.cells), ...Object.keys(resSheet?.cells ?? {})])) {
        const parsed = parseRange(addr)
        if (parsed) {
          if (parsed.bottom > rowCount) rowCount = parsed.bottom
          if (parsed.right > columnCount) columnCount = parsed.right
        }
      }
    }

    const usedRange = rowCount > 0 && columnCount > 0
      ? rangeAddress({ top: 1, left: 1, bottom: rowCount, right: columnCount })
      : null

    const cellAddrs = new Set([...Object.keys(sheet.cells), ...Object.keys(resSheet?.cells ?? {})])
    const cellCount = cellAddrs.size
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

  let maxR = 0
  let maxC = 0
  for (const addr of new Set([...Object.keys(sheet.cells), ...Object.keys(cachedSheet?.cells ?? {})])) {
    const p = parseRange(addr)
    if (p) {
      if (p.bottom > maxR) maxR = p.bottom
      if (p.right > maxC) maxC = p.right
    }
  }

  const bounds = resolveRangeBounds(options.range, { rows: maxR, columns: maxC }, maxCells)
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

  const cells: WorkbookRangeCell[] = []
  const rows: CellValue[][] | undefined = includeMatrix ? [] : undefined

  for (let r = bounds.top; r <= bounds.bottom; r++) {
    const rowValues: CellValue[] | undefined = rows ? [] : undefined
    for (let c = bounds.left; c <= bounds.right; c++) {
      const addr = cellAddress(r, c)
      const inp = sheet.cells[addr]
      const cc = cachedSheet?.cells[addr]
      const rawVal = cc ? cc.value : (inp?.value !== undefined && typeof inp.value !== 'object' ? inp.value : null)
      const value: CellValue = rawVal ?? null
      if (rowValues) rowValues.push(value)
      if (!inp && !cc && !includeEmpty) continue
      const styleObj = inp?.style !== undefined ? book.styles?.[inp.style] : undefined
      const nonEmptyStyle = styleObj && Object.keys(styleObj).length > 0 ? styleObj : undefined
      cells.push({
        cell: addr,
        row: r,
        col: c,
        value,
        type: cellValueType(value),
        ...(inp?.formula !== undefined ? { formula: inp.formula } : {}),
        ...(inp?.numberFormat !== undefined ? { numberFormat: String(inp.numberFormat) } : {}),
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
  if (o.clock !== undefined) {
    const c = object(o.clock, 'options.clock', 'a { now, seed } clock object')
    onlyKeys(c, 'options.clock', ['now', 'seed'])
    checkString(c.now, 'options.clock.now')
    checkNumber(c.seed, 'options.clock.seed', Number.MIN_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)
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

      if (s.rows !== undefined) {
        const matrix = array(s.rows, `${path}.rows`, 'a 2D array of cell values')
        for (let r = 0; r < matrix.length; r++) {
          const row = array(matrix[r], `${path}.rows[${r}]`, 'an array of cell values')
          for (let c = 0; c < row.length; c++) {
            const addr = cellAddress(r + 1, c + 1)
            const patch = matrixCellToPatch(name, addr, row[c], interpretFormulas, `${path}.rows[${r}][${c}]`)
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

      if (s.cells !== undefined) {
        const givenCells = object(s.cells, `${path}.cells`, 'a map of A1 cell addresses to CellInput')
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

  const session = createSession(bookInput, o.clock !== undefined ? { clock: o.clock as Clock } : undefined)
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
    const errors = collectErrorsFromResult(snap.result, snap.book, session)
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
  })
  try {
    const beforeSnap = session.getSnapshot()
    const errorsBefore = collectErrorsFromResult(beforeSnap.result, beforeSnap.book, session)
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
    const errorsAfter = collectErrorsFromResult(afterSnap.result, afterSnap.book, session)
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
  })
  try {
    const beforeSnap = session.getSnapshot()
    const errorsBefore = collectErrorsFromResult(beforeSnap.result, beforeSnap.book, session)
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
    const errorsAfter = collectErrorsFromResult(afterSnap.result, afterSnap.book, session)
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
  if (o.afterPassword !== undefined) checkString(o.afterPassword, 'options.afterPassword')
  const expectedBeforeBase = checkBaseOption(o.expectedBeforeBase, 'options.expectedBeforeBase')
  const expectedAfterBase = checkBaseOption(o.expectedAfterBase, 'options.expectedAfterBase')
  const failOnNewErrors = o.failOnNewErrors === undefined ? true : (checkBoolean(o.failOnNewErrors, 'options.failOnNewErrors'), o.failOnNewErrors as boolean)
  const verifyCachedValues = o.verifyCachedValues === undefined ? true : (checkBoolean(o.verifyCachedValues, 'options.verifyCachedValues'), o.verifyCachedValues as boolean)
  const maxChanges = o.maxChanges === undefined ? DEFAULT_MAX_CHANGES : (checkNumber(o.maxChanges, 'options.maxChanges', 0, 100_000, true), o.maxChanges as number)

  const beforePassword = (o.beforePassword ?? o.password) as string | undefined
  const afterPassword = (o.afterPassword ?? o.password) as string | undefined

  const beforePkg = await openPackage(before, {
    password: beforePassword,
    cryptoLimits: o.cryptoLimits as DecryptLimits | undefined,
    skipIntegrityCheck: o.skipIntegrityCheck as boolean | undefined,
  })
  const afterPkg = await openPackage(after, {
    password: afterPassword,
    cryptoLimits: o.cryptoLimits as DecryptLimits | undefined,
    skipIntegrityCheck: o.skipIntegrityCheck as boolean | undefined,
  })

  const findings: WorkbookVerificationFinding[] = []
  if (expectedBeforeBase !== undefined && expectedBeforeBase !== beforePkg.base) {
    findings.push({
      severity: 'error',
      code: 'BEFORE_BASE_MISMATCH',
      message: `Before workbook hash mismatch: expected ${expectedBeforeBase}, got ${beforePkg.base}`,
    })
  }
  if (expectedAfterBase !== undefined && expectedAfterBase !== afterPkg.base) {
    findings.push({
      severity: 'error',
      code: 'AFTER_BASE_MISMATCH',
      message: `After workbook hash mismatch: expected ${expectedAfterBase}, got ${afterPkg.base}`,
    })
  }

  const readOpts = {
    ...(o.locale !== undefined ? { locale: o.locale as string | Locale } : {}),
    ...(o.limits !== undefined ? { limits: o.limits as XlsxLimits } : {}),
  }
  const beforeRead = await readXlsx(beforePkg.plainBytes, Object.keys(readOpts).length ? readOpts : undefined)
  const afterRead = await readXlsx(afterPkg.plainBytes, Object.keys(readOpts).length ? readOpts : undefined)

  const sharedClock: Clock = (o.clock as Clock | undefined) ?? { now: '2026-01-01T00:00:00Z', seed: 1 }
  const beforeResult = compute(beforeRead.book, { clock: sharedClock, cached: beforeRead.cached })
  const afterResult = compute(afterRead.book, { clock: sharedClock, cached: afterRead.cached })

  const errorsBefore = collectErrorsFromResult(beforeResult, beforeRead.book)
  const errorsAfter = collectErrorsFromResult(afterResult, afterRead.book)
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
  for (let i = 0; i < afterRead.book.sheets.length; i++) {
    const bookSheet = afterRead.book.sheets[i]
    const cachedSheet = afterRead.cached.sheets[i]
    const computedSheet = afterResult.sheets[i]
    for (const [addr, cellInput] of Object.entries(bookSheet.cells)) {
      if (cellInput.formula === undefined) continue
      const computedCell: CellResult | undefined = computedSheet?.cells[addr]
      if (!computedCell) continue
      const cachedCell = cachedSheet?.cells[addr]
      const cachedVal = cachedCell?.value
      if (cachedVal === undefined || !sameValue(cachedVal, computedCell.value)) {
        cachedMismatches.push({
          sheet: bookSheet.name,
          cell: addr,
          cached: cachedVal,
          computed: computedCell.value,
        })
      }
    }
  }

  if (cachedMismatches.length > 0) {
    for (const m of cachedMismatches) {
      findings.push({
        severity: verifyCachedValues ? 'error' : 'warning',
        code: 'CACHED_VALUE_MISMATCH',
        message: `Cached formula value mismatch at ${m.sheet}!${m.cell}`,
        sheet: m.sheet,
        cell: m.cell,
      })
    }
  }

  const sheetsBefore = beforeRead.book.sheets.map((s) => s.name)
  const sheetsAfter = afterRead.book.sheets.map((s) => s.name)
  const beforeKeySet = new Set(sheetsBefore.map(caseKey))
  const afterKeySet = new Set(sheetsAfter.map(caseKey))
  const addedSheets = sheetsAfter.filter((name) => !beforeKeySet.has(caseKey(name)))
  const removedSheets = sheetsBefore.filter((name) => !afterKeySet.has(caseKey(name)))

  const diff = diffComputeSnapshots(beforeRead.book, beforeResult, afterRead.book, afterResult, maxChanges)

  return {
    ok: findings.every((f) => f.severity !== 'error'),
    beforeBase: beforePkg.base,
    afterBase: afterPkg.base,
    baseChanged: beforePkg.base !== afterPkg.base,
    beforeEncrypted: beforePkg.encrypted,
    afterEncrypted: afterPkg.encrypted,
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
  revision: number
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

  const pkg = await openPackage(input, {
    base: expectedBase,
    password: openPassword,
    cryptoLimits: o.cryptoLimits as DecryptLimits | undefined,
    skipIntegrityCheck: o.skipIntegrityCheck as boolean | undefined,
  })
  const readOpts = {
    ...(openLocale !== undefined ? { locale: openLocale } : {}),
    ...(openLimits !== undefined ? { limits: openLimits } : {}),
  }
  const read = await openKept(pkg.plainBytes, Object.keys(readOpts).length ? readOpts : undefined)
  const visual = await collectVisualMetadata(pkg.plainBytes, openLimits, read.issues)

  let inner: Session = createSession(read.book, {
    ...(o.clock !== undefined ? { clock: o.clock as Clock } : {}),
    cached: read.cached,
  })

  let currentBase = pkg.base
  let currentEncrypted = pkg.encrypted
  let currentEncryption = pkg.encryption
  let currentPassword = openPassword
  let revision = 0
  let savedRevision = 0
  let closed = false
  const undoStack: SessionFrame[] = []
  const redoStack: SessionFrame[] = []

  const ensureOpen = () => {
    if (closed) throw new AgentError('SESSION_CLOSED', 'Workbook session is closed')
  }

  const restoreFrame = (frame: SessionFrame) => {
    const prev = inner
    inner = createSession(frame.book, { clock: frame.clock })
    prev.close()
    revision = frame.revision
  }

  const sessionApi: WorkbookSession = {
    get base() {
      return currentBase
    },
    get revision() {
      return revision
    },
    get dirty() {
      return revision !== savedRevision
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
      const trial = createSession(beforeSnap.book, { clock: inner.clock })
      try {
        const errorsBefore = collectErrorsFromResult(beforeSnap.result, beforeSnap.book, trial)
        const trace = executeWorkbookOperations(trial, operations)
        const afterSnap = trial.getSnapshot()
        const errorsAfter = collectErrorsFromResult(afterSnap.result, afterSnap.book, trial)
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

      const beforeSnap: BookSnapshot = inner.getSnapshot()
      const beforeClock = inner.clock
      const beforeRevision = revision
      const errorsBefore = collectErrorsFromResult(beforeSnap.result, beforeSnap.book, inner)

      let trace: ReturnType<typeof executeWorkbookOperations>
      try {
        trace = executeWorkbookOperations(inner, operations)
      } catch (err) {
        // Atomic rollback: restore pre-batch workbook snapshot so no partial edits or stack mutations leak.
        restoreFrame({ book: beforeSnap.book, clock: beforeClock, revision: beforeRevision })
        throw err
      }

      if (maxUndo > 0) {
        undoStack.push({ book: beforeSnap.book, clock: beforeClock, revision: beforeRevision })
        while (undoStack.length > maxUndo) undoStack.shift()
      }
      redoStack.length = 0
      revision++

      const afterSnap = inner.getSnapshot()
      const errorsAfter = collectErrorsFromResult(afterSnap.result, afterSnap.book, inner)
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
      const prev = undoStack.pop()
      if (!prev) return null
      redoStack.push({ book: inner.getSnapshot().book, clock: inner.clock, revision })
      restoreFrame(prev)
      const snap = inner.getSnapshot()
      return {
        revision,
        history: { undo: undoStack.length, redo: redoStack.length },
        valuesHash: snap.result.hash,
        sheets: snap.book.sheets.map((s) => s.name),
        errors: collectErrorsFromResult(snap.result, snap.book, inner),
      }
    },

    redo(): WorkbookSessionUndoResult | null {
      ensureOpen()
      const next = redoStack.pop()
      if (!next) return null
      undoStack.push({ book: inner.getSnapshot().book, clock: inner.clock, revision })
      restoreFrame(next)
      const snap = inner.getSnapshot()
      return {
        revision,
        history: { undo: undoStack.length, redo: redoStack.length },
        valuesHash: snap.result.hash,
        sheets: snap.book.sheets.map((s) => s.name),
        errors: collectErrorsFromResult(snap.result, snap.book, inner),
      }
    },

    async save(saveOptions?: WorkbookSessionSaveOptions): Promise<WorkbookSessionSaveResult> {
      ensureOpen()
      const so = saveOptions === undefined ? {} : object(saveOptions, 'options', 'session save options')
      onlyOptions(so, 'options', ['savePassword', 'encryption', 'writeValues', 'prefixes', 'locale'])
      const savePassword = checkSavePasswordField(so.savePassword, 'options.savePassword')
      const encryption = checkEncryptionOptions(so.encryption, 'options.encryption')
      const writeValues = so.writeValues === undefined ? true : (checkBoolean(so.writeValues, 'options.writeValues'), so.writeValues as boolean)
      if (so.prefixes !== undefined) checkOneOf(so.prefixes, 'options.prefixes', ['keep', 'repair'])

      const snap = inner.getSnapshot()
      const written = await writeKept(pkg.plainBytes, snap, {
        ...(so.locale !== undefined ? { locale: so.locale as string | Locale } : openLocale !== undefined ? { locale: openLocale } : {}),
        ...(openLimits !== undefined ? { limits: openLimits } : {}),
        values: 'require',
        writeValues,
        ...(so.prefixes !== undefined ? { prefixes: so.prefixes as 'keep' | 'repair' } : {}),
      })
      const outPassword = resolveSavePassword(savePassword, currentEncrypted, currentPassword)
      const { data, encrypted } = await maybeEncryptOutput(written.data, outPassword, encryption)
      const beforeBase = currentBase
      const afterBase = sha256BytesHex(data)
      currentBase = afterBase
      currentEncrypted = encrypted
      currentPassword = outPassword
      currentEncryption = encrypted ? inspectWorkbookEncryption(data) : undefined
      savedRevision = revision
      return {
        data,
        beforeBase,
        base: afterBase,
        encrypted,
        revision,
        valuesHash: snap.result.hash,
        errors: collectErrorsFromResult(snap.result, snap.book, inner),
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
