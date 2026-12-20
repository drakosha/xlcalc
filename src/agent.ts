/**
 * The `./agent` subpath: high-level, JSON-serializable workbook inspection, search, range reading,
 * preview, editing, verification, creation, and stateful sessions for tool-calling agents.
 *
 * Uses WebCrypto SHA-256 for optimistic concurrency (`base`), `openKept` / `writeKept` to preserve
 * unsupported workbook parts, and `@oxset/ooxml/crypto` (via `./xlsx/crypto`) for encrypted files.
 * Engine calls are imported from `./index.js` so standalone consumers get all formula functions.
 */
import {
  CalcError,
  InputError,
  colLetters,
  compute,
  createSession,
  errorText,
  parseCell,
  parseRange,
  sameValue,
  type AddressMove,
  type Book,
  type BookInput,
  type CalcLimits,
  type CellChange,
  type CellReadField,
  type CellResult,
  type CellStyle,
  type CellValue,
  type Clock,
  type ComputeResult,
  type Diagnostic,
  type EditOptions,
  type ErrorCode,
  type LayoutEdit,
  type NameInput,
  type RangeRef,
  type ReadCell,
  type Session,
  type SessionOperation,
  type SheetInput,
  type StructureOp,
} from './index.js'
import { strict, strictMethods } from './strict-args.js'
import { readXlsx, writeXlsx, type XlsxIssue, type XlsxLimits, type XlsxRead } from './xlsx.js'
import { KeptRefusal, openKept, writeKept, type KeptRefusalCode } from './xlsx-keep.js'
import {
  CryptoError,
  decryptWorkbook,
  encryptWorkbook,
  inspectWorkbookEncryption,
  isEncryptedWorkbook,
  type CryptoErrorCode,
  type DecryptLimits,
  type EncryptOptions,
  type EncryptionSummary,
} from './xlsx-crypto.js'
import { fileBytes } from './xlsx/read/book.js'
import { CARRIER_PREFIX } from './xlsx/write/book.js'
import { checkNames } from './input.js'
import { array, checkBoolean, checkNumber, checkString, isObject, object, onlyKeys, onlyOptions } from './input/basic.js'
import { checkBase } from './session/answer.js'
import { snapshotBook } from './session/snapshot.js'
import { run } from './exec/budget.js'
import { layerOf } from './looks/sheet.js'
import type { Locale } from './locale/types.js'

declare const crypto: {
  readonly subtle: {
    digest(algorithm: 'SHA-256', data: Uint8Array): Promise<ArrayBuffer>
  }
}

export {
  /** The refusal of `@oxset/ooxml/crypto`: its `code` says why (`CryptoErrorCode`), as `WRONG_PASSWORD` for a wrong password. */
  CryptoError,
  /** Why a protected file was refused: `WRONG_PASSWORD`, `INTEGRITY_FAILED`, `UNSUPPORTED_ENCRYPTION`, `INVALID_CONTAINER` or `LIMIT_EXCEEDED`. */
  type CryptoErrorCode,
  /** `writeKept`'s refusal: the change would leave a part of the file pointing at the wrong cells. */
  KeptRefusal,
  /** Why `writeKept` refuses an edit over an original file. */
  type KeptRefusalCode,
  /** Error thrown when caller input is invalid or a patch base is stale. */
  InputError,
  /** Whether the bytes are a password-protected workbook. Reads no password and decrypts nothing. */
  isEncryptedWorkbook,
  /** How a password-protected workbook is encrypted, read without its password. */
  inspectWorkbookEncryption,
}

/** The names of the operations supported by the workbook agent API. */
export type WorkbookAgentOpName =
  | 'setCells'
  | 'replaceCells'
  | 'clearCells'
  | 'patchCells'
  | 'setNames'
  | 'setStyles'
  | 'setLayout'
  | 'insertRows'
  | 'deleteRows'
  | 'insertColumns'
  | 'deleteColumns'
  | 'moveRange'
  | 'copyRange'
  | 'fillRange'
  | 'mergeCells'
  | 'unmergeCells'
  | 'sortRange'
  | 'insertSheet'
  | 'deleteSheet'
  | 'renameSheet'
  | 'moveSheet'
  | 'addTable'
  | 'deleteTable'

/** One structured workbook operation over a session. */
export type WorkbookAgentOp =
  | SessionOperation
  | Extract<
      StructureOp,
      {
        op:
          | 'insertRows'
          | 'deleteRows'
          | 'insertColumns'
          | 'deleteColumns'
          | 'moveRange'
          | 'copyRange'
          | 'fillRange'
          | 'mergeCells'
          | 'unmergeCells'
          | 'sortRange'
          | 'insertSheet'
          | 'deleteSheet'
          | 'renameSheet'
          | 'moveSheet'
          | 'addTable'
          | 'deleteTable'
      }
    >

/** One entry in the catalog of workbook agent operations. */
export interface WorkbookOperationInfo {
  /** Discriminant name (`op`) used in patch operations. */
  name: WorkbookAgentOpName
  /** Short description of what the operation does. */
  summary: string
}

/** Common options for opening an existing workbook via the agent API. */
export interface WorkbookAgentOpenOptions {
  /** Password for decrypting an encrypted workbook. */
  password?: string
  /** Skip Agile integrity verification during decryption. */
  skipIntegrityCheck?: boolean
  /** Decryption size and spin-count limits. */
  cryptoLimits?: DecryptLimits
  /** ZIP inflation limits when reading the workbook package. */
  limits?: XlsxLimits
  /** Limits applied to formula calculation and session edits. */
  calcLimits?: CalcLimits
  /** Fixed clock for deterministic volatile formulas. */
  clock?: Clock
  /** Locale tag or object for reader/writer messages and refusals. */
  locale?: string | Locale
}

/** Options for creating a new workbook. */
export interface CreateWorkbookOptions {
  /** Sheets to include; defaults to a single empty `Sheet1`. */
  sheets?: SheetInput[]
  /** Defined names to include. */
  names?: NameInput[]
  /** Cell styles table referenced by index. */
  styles?: CellStyle[]
  /** Locale tag for workbook calculation and writer messages. */
  locale?: string
  /** Date system (`1900` or `1904`). */
  dateSystem?: 1900 | 1904
  /** Active visible sheet name. */
  activeSheet?: string
  /** Default workbook font. */
  font?: BookInput['font']
  /** Fixed clock for deterministic initial calculation. */
  clock?: Clock
  /** Limits applied to initial formula calculation. */
  calcLimits?: CalcLimits
  /** When set, encrypt the output workbook with this password. */
  password?: string
  /** Additional Agile encryption options used when `password` is set. */
  encryptOptions?: Omit<EncryptOptions, 'password'>
}

/** Options for inspecting a workbook. */
export type InspectWorkbookOptions = WorkbookAgentOpenOptions

/** Summary of one worksheet returned by `inspectWorkbook`. */
export interface WorkbookSheetSummary {
  /** Sheet name. */
  name: string
  /** Bounding A1 range covering all used cells, or `null` for an empty sheet. */
  usedRange: string | null
  /** Number of non-empty stored or spilled cells. */
  cellCount: number
  /** Number of cells containing formulas. */
  formulaCount: number
  /** Number of cells whose computed value is an error. */
  errorCount: number
  /** Merged cell ranges on the sheet. */
  merges: string[]
  /** Names and ranges of Excel tables on the sheet. */
  tables: { name: string; range: string }[]
}

/** Summary of an inspected workbook. */
export interface WorkbookInspection {
  /** SHA-256 hex digest of the input bytes. */
  base: string
  /** Whether the input bytes are an encrypted Office compound container. */
  encrypted: boolean
  /** Encryption parameters when `encrypted` is true; `null` otherwise. */
  encryption: EncryptionSummary | null
  /** Worksheet summaries in workbook order. Empty when encrypted and no password was given. */
  sheets: WorkbookSheetSummary[]
  /** User-defined names (hidden `_xlcalc.keep.*` carrier names are filtered out). */
  names: NameInput[]
  /** Issues reported while reading the workbook package. */
  issues: XlsxIssue[]
  /** Calculation diagnostics (errors and broken names). */
  diagnostics: Diagnostic[]
}

/** Target range and pagination options for `readWorkbookRange`. */
export interface ReadWorkbookRangeTarget {
  /** Sheet name to read from. */
  sheet: string
  /** A1 range to read; defaults to the sheet's used range (or `A1:A1` if empty). */
  range?: string
  /** Maximum number of cells to return (default 1000, max 10000). */
  maxCells?: number
  /** Continuation cursor from a previous page. */
  cursor?: string
  /** When true, count all cells matching the query even past `maxCells`. */
  count?: boolean
  /** Fields to include for each cell. */
  fields?: CellReadField[]
  /** Specific 1-based row numbers to include, ascending. */
  rows?: number[]
}

/** Result of reading a range from a workbook. */
export interface WorkbookRangeResult {
  /** SHA-256 hex digest of the input bytes. */
  base: string
  /** Sheet name that was read. */
  sheet: string
  /** Effective A1 range that was read. */
  range: string
  /** Session revision (always `0` for stateless reads). */
  revision: number
  /** Clock used for the calculation. */
  clock: Clock
  /** Whether more cells remain beyond this page. */
  truncated: boolean
  /** Continuation cursor when `truncated` is true. */
  cursor?: string
  /** Total matching cells when `count` was requested. */
  total?: number
  /** Returned cells in row-major order. */
  cells: ReadCell[]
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

/** Optimistic-concurrency patch targeting a specific workbook version (`base`). */
export interface WorkbookAgentPatch {
  /** Expected SHA-256 hex digest of the input bytes. */
  base: string
  /** Operations to apply sequentially and atomically. */
  changes: WorkbookAgentOp[]
}

/** Preview of applying a patch without writing a ZIP file. */
export interface WorkbookEditPreview {
  /** SHA-256 hex digest of the input bytes. */
  base: string
  /** Cell changes produced by the patch (capped by `maxChanges` if large). */
  changes: CellChange[]
  /** Total number of unique cells changed. */
  totalChanges: number
  /** Whether `changes` was truncated. */
  truncated: boolean
  /** Sheet names before applying the patch. */
  beforeSheets: string[]
  /** Sheet names after applying the patch. */
  afterSheets: string[]
  /** Names of sheets whose layout changed. */
  layout: string[]
  /** Address moves caused by structure operations. */
  moved: AddressMove[]
  /** Calculation diagnostics after applying the patch. */
  diagnostics: Diagnostic[]
  /** Reader issues from opening the workbook. */
  issues: XlsxIssue[]
  /** Sheet summaries after applying the patch. */
  summary: WorkbookSheetSummary[]
}

/** Options for `editWorkbook`. */
export interface EditWorkbookOptions extends WorkbookAgentOpenOptions {
  /** Store updated cached formula values even when nothing else changed (default `true`). */
  writeValues?: boolean
  /** Fall back to full `writeXlsx` rewrite when `writeKept` throws `KeptRefusal` (default `false`). */
  fallbackRewrite?: boolean
  /** Encrypt the output workbook with this password. */
  savePassword?: string
  /** Explicitly allow saving an encrypted workbook without a password (plaintext output). Defaults to `false`. */
  allowDecryptSave?: boolean
  /** Additional Agile encryption options used when `savePassword` is set. */
  encryptOptions?: Omit<EncryptOptions, 'password'>
}

/** Result of editing a workbook and serializing it to bytes. */
export interface WorkbookEditResult {
  /** Resulting workbook bytes (encrypted if `savePassword` was set). */
  bytes: Uint8Array
  /** SHA-256 hex digest of `bytes`. */
  base: string
  /** Whether `bytes` differs from the input bytes. */
  changed: boolean
  /** Write strategy used: `keep` (`writeKept`) or `rewrite` (`writeXlsx`). */
  strategy: 'keep' | 'rewrite'
  /** Issues reported while reading or writing the workbook. */
  issues: XlsxIssue[]
  /** Calculation diagnostics after applying the patch. */
  diagnostics: Diagnostic[]
  /** Sheet summaries after applying the patch. */
  summary: WorkbookSheetSummary[]
}

/** Options for `verifyWorkbookEdit`. */
export interface VerifyWorkbookOptions {
  /** Shared password used for both workbooks when per-side passwords are omitted. */
  password?: string
  /** Password for the `beforeData` workbook. */
  beforePassword?: string
  /** Password for the `afterData` workbook. */
  afterPassword?: string
  /** Skip Agile integrity verification during decryption. */
  skipIntegrityCheck?: boolean
  /** Decryption limits. */
  cryptoLimits?: DecryptLimits
  /** ZIP inflation limits. */
  limits?: XlsxLimits
  /** Formula calculation limits. */
  calcLimits?: CalcLimits
  /** Fixed clock for deterministic recalculation of both workbooks. */
  clock?: Clock
  /** Locale tag or object for issue messages. */
  locale?: string | Locale
}

/** One formula error introduced between before and after workbooks. */
export interface WorkbookFormulaError {
  /** Sheet name. */
  sheet: string
  /** Cell address. */
  cell: string
  /** Error code. */
  code: ErrorCode
  /** Formatted Excel error text (for example `#REF!`, `#DIV/0!`). */
  error: string
  /** Formula text if present. */
  formula?: string
}

/** One cached-vs-computed value mismatch in the edited workbook. */
export interface WorkbookCachedMismatch {
  /** Sheet name. */
  sheet: string
  /** Cell address. */
  cell: string
  /** Value stored in the file. */
  cached: CellValue
  /** Value computed by the engine. */
  computed: CellValue
}

/** Verification-level diagnostic reported when a workbook fails to open or fails an encryption check. */
export interface WorkbookVerifyDiagnostic {
  /** Discriminant distinguishing verification-level failures from cell/name calculation diagnostics. */
  kind: 'verify'
  /** Which workbook side failed (`before` or `after`). */
  side: 'before' | 'after'
  /** Machine-readable diagnostic code. */
  code: 'open_failed' | 'unencrypted_after'
  /** Human-readable description of the verification failure. */
  message: string
}

/** Verification report comparing a workbook before and after an edit. */
export interface WorkbookVerifyResult {
  /** True when there are no new formula errors, no cached-vs-computed mismatches, and no verification failures. */
  ok: boolean
  /** Diagnostics from recalculating the after workbook, plus any verification-level failures. */
  diagnostics: (Diagnostic | WorkbookVerifyDiagnostic)[]
  /** SHA-256 hex digest of `beforeData`. */
  beforeBase: string
  /** SHA-256 hex digest of `afterData`. */
  afterBase: string
  /** Sheet summaries before the edit. */
  beforeSheets: WorkbookSheetSummary[]
  /** Sheet summaries after the edit. */
  afterSheets: WorkbookSheetSummary[]
  /** Formula errors present in `afterData` that were not present with the same code in `beforeData`. */
  newErrors: WorkbookFormulaError[]
  /** Cached formula values in `afterData` that disagree with freshly computed values. */
  cachedMismatches: WorkbookCachedMismatch[]
  /** Read issues reported for `afterData`. */
  issues: XlsxIssue[]
  /** Whether `beforeData` and `afterData` are encrypted. */
  encrypted: { before: boolean; after: boolean }
}

/** Options for saving a stateful `WorkbookAgentSession`. */
export interface WorkbookAgentSaveOptions {
  /** Encrypt the output workbook with this password. */
  password?: string
  /** Explicitly allow saving an encrypted workbook without a password (plaintext output). Defaults to `false`. */
  allowDecryptSave?: boolean
  /** Store updated cached formula values even when nothing else changed (default `true`). */
  writeValues?: boolean
  /** Fall back to full `writeXlsx` rewrite when `writeKept` throws `KeptRefusal` (default `false`). */
  fallbackRewrite?: boolean
  /** Additional Agile encryption options used when `password` is set. */
  encryptOptions?: Omit<EncryptOptions, 'password'>
}

/** Result of applying operations on a `WorkbookAgentSession`. */
export interface WorkbookAgentApplyResult {
  /** Current session revision after applying operations. */
  revision: number
  /** Cell changes produced by the operations. */
  changes: CellChange[]
  /** Sheets whose layout changed. */
  layout: string[]
  /** Address moves from structure operations. */
  moved: AddressMove[]
  /** Calculation diagnostics after applying operations. */
  diagnostics: Diagnostic[]
}

/** Stateful workbook editing session facade for MCP servers and multi-step agents. */
export interface WorkbookAgentSession {
  /** Current revision number (0 when opened, incremented by edits, undo, and redo). */
  readonly revision: number
  /** SHA-256 hex digest of the input bytes that opened the session. */
  readonly base: string
  /** Returns a JSON-serializable inspection summary of the current workbook state. */
  inspect(): WorkbookInspection
  /** Reads a cell range from the current workbook state. */
  readRange(target: ReadWorkbookRangeTarget): WorkbookRangeResult
  /** Searches cells in the current workbook state. */
  search(query: SearchWorkbookQuery): WorkbookSearchResult
  /** Applies a sequence of operations atomically; throws and rolls back on failure. */
  applyChanges(ops: WorkbookAgentOp[], options?: EditOptions): WorkbookAgentApplyResult
  /** Undoes the most recent `applyChanges` call; returns `true` if undone. */
  undo(): boolean
  /** Redoes the most recently undone `applyChanges` call; returns `true` if redone. */
  redo(): boolean
  /** Saves the current workbook state over the original bytes (preserving unsupported parts). */
  save(options?: WorkbookAgentSaveOptions): Promise<WorkbookEditResult>
  /** Closes the session and releases its in-memory state and undo history. */
  close(): void
}

const OPERATIONS: readonly WorkbookOperationInfo[] = [
  { name: 'setCells', summary: 'Set or merge fields of one or more cells (null clears content).' },
  { name: 'replaceCells', summary: 'Replace one or more cells completely (null removes the cell).' },
  { name: 'clearCells', summary: 'Clear contents, formats, or all data from ranges.' },
  { name: 'patchCells', summary: 'Apply formatting patches (style, numberFormat, note, link, meta) to cells or ranges.' },
  { name: 'setNames', summary: 'Replace user-defined names while preserving hidden _xlcalc.keep.* carriers.' },
  { name: 'setStyles', summary: 'Replace the workbook style table.' },
  { name: 'setLayout', summary: 'Update sheet layout (columns, rows, merges, frozen panes, filters, validations, conditional formats, print settings).' },
  { name: 'insertRows', summary: 'Insert rows before a 1-based row number.' },
  { name: 'deleteRows', summary: 'Delete one or more rows starting at a 1-based row number.' },
  { name: 'insertColumns', summary: 'Insert columns before a column letter.' },
  { name: 'deleteColumns', summary: 'Delete one or more columns starting at a column letter.' },
  { name: 'moveRange', summary: 'Cut and paste a range so its top-left cell lands on `to`.' },
  { name: 'copyRange', summary: 'Copy and paste (with optional Paste Special flags) a range to `to`.' },
  { name: 'fillRange', summary: 'Auto-fill a source range over a target range extending along one axis.' },
  { name: 'mergeCells', summary: 'Merge cells in a range (optionally across or centered).' },
  { name: 'unmergeCells', summary: 'Unmerge merged areas overlapping a range.' },
  { name: 'sortRange', summary: 'Sort rows or columns inside a range.' },
  { name: 'insertSheet', summary: 'Insert a new empty sheet.' },
  { name: 'deleteSheet', summary: 'Delete a sheet.' },
  { name: 'renameSheet', summary: 'Rename a sheet.' },
  { name: 'moveSheet', summary: 'Move a sheet to a new position.' },
  { name: 'addTable', summary: 'Create a table over a sheet range.' },
  { name: 'deleteTable', summary: 'Delete a table and its cells.' },
]

const OPERATION_NAMES = new Set<string>(OPERATIONS.map((o) => o.name))

const SESSION_OP_NAMES = new Set<string>([
  'setCells',
  'replaceCells',
  'clearCells',
  'patchCells',
  'setNames',
  'setStyles',
  'setLayout',
])

const CELL_REF_SCHEMA: Record<string, unknown> = {
  type: 'object',
  properties: {
    sheet: { type: 'string' },
    cell: { type: 'string' },
  },
  required: ['sheet', 'cell'],
  additionalProperties: false,
}

const RANGE_REF_SCHEMA: Record<string, unknown> = {
  type: 'object',
  properties: {
    sheet: { type: 'string' },
    range: { type: 'string' },
  },
  required: ['sheet', 'range'],
  additionalProperties: false,
}

const OP_SCHEMAS: Record<WorkbookAgentOpName, Record<string, unknown>> = {
  setCells: {
    type: 'object',
    properties: {
      op: { const: 'setCells' },
      edits: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            sheet: { type: 'string' },
            cell: { type: 'string' },
            input: { type: ['object', 'null'] },
          },
          required: ['sheet', 'cell', 'input'],
          additionalProperties: false,
        },
      },
    },
    required: ['op', 'edits'],
    additionalProperties: false,
  },
  replaceCells: {
    type: 'object',
    properties: {
      op: { const: 'replaceCells' },
      edits: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            sheet: { type: 'string' },
            cell: { type: 'string' },
            input: { type: ['object', 'null'] },
          },
          required: ['sheet', 'cell', 'input'],
          additionalProperties: false,
        },
      },
    },
    required: ['op', 'edits'],
    additionalProperties: false,
  },
  clearCells: {
    type: 'object',
    properties: {
      op: { const: 'clearCells' },
      ranges: { type: 'array', items: RANGE_REF_SCHEMA },
      what: { enum: ['contents', 'formats', 'all'] },
    },
    required: ['op', 'ranges', 'what'],
    additionalProperties: false,
  },
  patchCells: {
    type: 'object',
    properties: {
      op: { const: 'patchCells' },
      patches: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            sheet: { type: 'string' },
            cell: { type: 'string' },
            range: { type: 'string' },
            set: { type: 'object' },
          },
          required: ['sheet', 'set'],
          oneOf: [
            { required: ['cell'] },
            { required: ['range'] },
          ],
          additionalProperties: false,
        },
      },
    },
    required: ['op', 'patches'],
    additionalProperties: false,
  },
  setNames: {
    type: 'object',
    properties: {
      op: { const: 'setNames' },
      names: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            name: { type: 'string' },
            ref: { type: 'string' },
            scope: { type: 'string' },
            hidden: { type: 'boolean' },
          },
          required: ['name', 'ref'],
          additionalProperties: false,
        },
      },
    },
    required: ['op', 'names'],
    additionalProperties: false,
  },
  setStyles: {
    type: 'object',
    properties: {
      op: { const: 'setStyles' },
      styles: { type: 'array', items: { type: 'object' } },
    },
    required: ['op', 'styles'],
    additionalProperties: false,
  },
  setLayout: {
    type: 'object',
    properties: {
      op: { const: 'setLayout' },
      edits: { type: 'array', items: { type: 'object' } },
    },
    required: ['op', 'edits'],
    additionalProperties: false,
  },
  insertRows: {
    type: 'object',
    properties: {
      op: { const: 'insertRows' },
      sheet: { type: 'string' },
      row: { type: 'integer', minimum: 1 },
      count: { type: 'integer', minimum: 1 },
    },
    required: ['op', 'sheet', 'row'],
    additionalProperties: false,
  },
  deleteRows: {
    type: 'object',
    properties: {
      op: { const: 'deleteRows' },
      sheet: { type: 'string' },
      row: { type: 'integer', minimum: 1 },
      count: { type: 'integer', minimum: 1 },
    },
    required: ['op', 'sheet', 'row'],
    additionalProperties: false,
  },
  insertColumns: {
    type: 'object',
    properties: {
      op: { const: 'insertColumns' },
      sheet: { type: 'string' },
      column: { type: 'string' },
      count: { type: 'integer', minimum: 1 },
    },
    required: ['op', 'sheet', 'column'],
    additionalProperties: false,
  },
  deleteColumns: {
    type: 'object',
    properties: {
      op: { const: 'deleteColumns' },
      sheet: { type: 'string' },
      column: { type: 'string' },
      count: { type: 'integer', minimum: 1 },
    },
    required: ['op', 'sheet', 'column'],
    additionalProperties: false,
  },
  moveRange: {
    type: 'object',
    properties: {
      op: { const: 'moveRange' },
      from: RANGE_REF_SCHEMA,
      to: CELL_REF_SCHEMA,
    },
    required: ['op', 'from', 'to'],
    additionalProperties: false,
  },
  copyRange: {
    type: 'object',
    properties: {
      op: { const: 'copyRange' },
      from: RANGE_REF_SCHEMA,
      to: RANGE_REF_SCHEMA,
      withMeta: { type: 'boolean' },
      paste: {
        enum: [
          'all',
          'values',
          'formulas',
          'formats',
          'validation',
          'valuesAndNumberFormats',
          'formulasAndNumberFormats',
          'columnWidths',
          'allExceptBorders',
          'notes',
          'allMergingConditionalFormats',
        ],
      },
      transpose: { type: 'boolean' },
      operation: { enum: ['add', 'subtract', 'multiply', 'divide'] },
      skipBlanks: { type: 'boolean' },
    },
    required: ['op', 'from', 'to'],
    additionalProperties: false,
  },
  fillRange: {
    type: 'object',
    properties: {
      op: { const: 'fillRange' },
      sheet: { type: 'string' },
      range: { type: 'string' },
      to: { type: 'string' },
      type: { enum: ['default', 'series', 'copy'] },
    },
    required: ['op', 'sheet', 'range', 'to'],
    additionalProperties: false,
  },
  mergeCells: {
    type: 'object',
    properties: {
      op: { const: 'mergeCells' },
      sheet: { type: 'string' },
      range: { type: 'string' },
      across: { type: 'boolean' },
      center: { type: 'boolean' },
    },
    required: ['op', 'sheet', 'range'],
    additionalProperties: false,
  },
  unmergeCells: {
    type: 'object',
    properties: {
      op: { const: 'unmergeCells' },
      sheet: { type: 'string' },
      range: { type: 'string' },
    },
    required: ['op', 'sheet', 'range'],
    additionalProperties: false,
  },
  sortRange: {
    type: 'object',
    properties: {
      op: { const: 'sortRange' },
      sheet: { type: 'string' },
      sort: { type: 'object' },
    },
    required: ['op', 'sheet', 'sort'],
    additionalProperties: false,
  },
  insertSheet: {
    type: 'object',
    properties: {
      op: { const: 'insertSheet' },
      name: { type: 'string' },
      before: { type: 'string' },
    },
    required: ['op', 'name'],
    additionalProperties: false,
  },
  deleteSheet: {
    type: 'object',
    properties: {
      op: { const: 'deleteSheet' },
      sheet: { type: 'string' },
    },
    required: ['op', 'sheet'],
    additionalProperties: false,
  },
  renameSheet: {
    type: 'object',
    properties: {
      op: { const: 'renameSheet' },
      sheet: { type: 'string' },
      name: { type: 'string' },
    },
    required: ['op', 'sheet', 'name'],
    additionalProperties: false,
  },
  moveSheet: {
    type: 'object',
    properties: {
      op: { const: 'moveSheet' },
      sheet: { type: 'string' },
      before: { type: 'string' },
    },
    required: ['op', 'sheet'],
    additionalProperties: false,
  },
  addTable: {
    type: 'object',
    properties: {
      op: { const: 'addTable' },
      sheet: { type: 'string' },
      table: { type: 'object' },
    },
    required: ['op', 'sheet', 'table'],
    additionalProperties: false,
  },
  deleteTable: {
    type: 'object',
    properties: {
      op: { const: 'deleteTable' },
      table: { type: 'string' },
    },
    required: ['op', 'table'],
    additionalProperties: false,
  },
}

const OPEN_OPTION_KEYS = ['password', 'skipIntegrityCheck', 'cryptoLimits', 'limits', 'calcLimits', 'clock', 'locale'] as const
const CREATE_OPTION_KEYS = ['sheets', 'names', 'styles', 'locale', 'dateSystem', 'activeSheet', 'font', 'clock', 'calcLimits', 'password', 'encryptOptions'] as const
const EDIT_OPTION_KEYS = [...OPEN_OPTION_KEYS, 'writeValues', 'fallbackRewrite', 'savePassword', 'allowDecryptSave', 'encryptOptions'] as const
const VERIFY_OPTION_KEYS = ['password', 'beforePassword', 'afterPassword', 'skipIntegrityCheck', 'cryptoLimits', 'limits', 'calcLimits', 'clock', 'locale'] as const
const SAVE_OPTION_KEYS = ['password', 'allowDecryptSave', 'writeValues', 'fallbackRewrite', 'encryptOptions'] as const
const ENCRYPT_OPTION_KEYS = ['scheme', 'keyBits', 'hashAlgorithm', 'spinCount'] as const
const CRYPTO_LIMIT_KEYS = ['maxPackageBytes', 'maxSpinCount'] as const
const TARGET_KEYS = ['sheet', 'range', 'maxCells', 'cursor', 'count', 'fields', 'rows'] as const
const QUERY_KEYS = ['query', 'sheet', 'range', 'ranges', 'in', 'caseSensitive', 'wildcards', 'wholeCell', 'byColumns', 'skipHidden', 'maxCells', 'cursor', 'count', 'fields', 'rows'] as const

const CARRIER_PREFIX_LOWER = CARRIER_PREFIX.toLowerCase()

function checkCryptoLimits(v: unknown, path: string): DecryptLimits {
  const o = object(v, path, 'limits such as { maxPackageBytes: 67108864 }')
  onlyKeys(o, path, CRYPTO_LIMIT_KEYS)
  if (o.maxPackageBytes !== undefined) checkNumber(o.maxPackageBytes, `${path}.maxPackageBytes`, 1, Number.MAX_SAFE_INTEGER, true)
  if (o.maxSpinCount !== undefined) checkNumber(o.maxSpinCount, `${path}.maxSpinCount`, 0, Number.MAX_SAFE_INTEGER, true)
  return o as DecryptLimits
}

function checkEncryptOptions(v: unknown, path: string): Omit<EncryptOptions, 'password'> {
  const o = object(v, path, 'encryption options such as { spinCount: 100000 }')
  onlyKeys(o, path, ENCRYPT_OPTION_KEYS)
  return o as Omit<EncryptOptions, 'password'>
}

function checkOpenOptionFields(o: Record<string, unknown>, path: string): void {
  if (o.password !== undefined) checkString(o.password, `${path}.password`)
  if (o.skipIntegrityCheck !== undefined) checkBoolean(o.skipIntegrityCheck, `${path}.skipIntegrityCheck`)
  if (o.cryptoLimits !== undefined) checkCryptoLimits(o.cryptoLimits, `${path}.cryptoLimits`)
}

function checkOpenOptions(options: unknown, path = 'options'): WorkbookAgentOpenOptions {
  if (options === undefined) return {}
  const o = object(options, path, 'options such as { password: "secret" }')
  onlyOptions(o, path, OPEN_OPTION_KEYS)
  checkOpenOptionFields(o, path)
  return o as WorkbookAgentOpenOptions
}

function checkCreateOptions(options: unknown): CreateWorkbookOptions {
  if (options === undefined) return {}
  const o = object(options, 'options', 'workbook creation options')
  onlyOptions(o, 'options', CREATE_OPTION_KEYS)
  if (o.password !== undefined) checkString(o.password, 'options.password')
  if (o.encryptOptions !== undefined) checkEncryptOptions(o.encryptOptions, 'options.encryptOptions')
  return o as CreateWorkbookOptions
}

function checkEditOptions(options: unknown): EditWorkbookOptions {
  if (options === undefined) return {}
  const o = object(options, 'options', 'workbook edit options')
  onlyOptions(o, 'options', EDIT_OPTION_KEYS)
  checkOpenOptionFields(o, 'options')
  if (o.writeValues !== undefined) checkBoolean(o.writeValues, 'options.writeValues')
  if (o.fallbackRewrite !== undefined) checkBoolean(o.fallbackRewrite, 'options.fallbackRewrite')
  if (o.savePassword !== undefined) checkString(o.savePassword, 'options.savePassword')
  if (o.allowDecryptSave !== undefined) checkBoolean(o.allowDecryptSave, 'options.allowDecryptSave')
  if (o.encryptOptions !== undefined) checkEncryptOptions(o.encryptOptions, 'options.encryptOptions')
  return o as EditWorkbookOptions
}

function checkVerifyOptions(options: unknown): VerifyWorkbookOptions {
  if (options === undefined) return {}
  const o = object(options, 'options', 'workbook verification options')
  onlyOptions(o, 'options', VERIFY_OPTION_KEYS)
  if (o.password !== undefined) checkString(o.password, 'options.password')
  if (o.beforePassword !== undefined) checkString(o.beforePassword, 'options.beforePassword')
  if (o.afterPassword !== undefined) checkString(o.afterPassword, 'options.afterPassword')
  if (o.skipIntegrityCheck !== undefined) checkBoolean(o.skipIntegrityCheck, 'options.skipIntegrityCheck')
  if (o.cryptoLimits !== undefined) checkCryptoLimits(o.cryptoLimits, 'options.cryptoLimits')
  return o as VerifyWorkbookOptions
}

function checkSaveOptions(options: unknown): WorkbookAgentSaveOptions {
  if (options === undefined) return {}
  const o = object(options, 'options', 'workbook save options')
  onlyOptions(o, 'options', SAVE_OPTION_KEYS)
  if (o.password !== undefined) checkString(o.password, 'options.password')
  if (o.allowDecryptSave !== undefined) checkBoolean(o.allowDecryptSave, 'options.allowDecryptSave')
  if (o.writeValues !== undefined) checkBoolean(o.writeValues, 'options.writeValues')
  if (o.fallbackRewrite !== undefined) checkBoolean(o.fallbackRewrite, 'options.fallbackRewrite')
  if (o.encryptOptions !== undefined) checkEncryptOptions(o.encryptOptions, 'options.encryptOptions')
  return o as WorkbookAgentSaveOptions
}

/** Computes a lowercase hex SHA-256 digest of `bytes` using WebCrypto. */
async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const copy = new Uint8Array(bytes.byteLength)
  copy.set(bytes)
  const digest = await crypto.subtle.digest('SHA-256', copy)
  const out = new Uint8Array(digest)
  let hex = ''
  for (let i = 0; i < out.length; i++) hex += out[i].toString(16).padStart(2, '0')
  return hex
}

function isSystemCarrierName(n: NameInput): boolean {
  return n.hidden === true && n.scope === undefined && n.name.startsWith(CARRIER_PREFIX)
}

function isReservedCarrierName(n: NameInput): boolean {
  return n.scope === undefined && n.name.toLowerCase().startsWith(CARRIER_PREFIX_LOWER)
}

function mergeNamesPreservingCarriers(session: Session, incoming: unknown, path: string): NameInput[] {
  const checked = checkNames(incoming, path)
  for (let i = 0; i < checked.length; i++) {
    if (isReservedCarrierName(checked[i])) {
      throw new InputError(`${path}[${i}].name`, `global names starting with ${JSON.stringify(CARRIER_PREFIX)} are reserved for workbook preservation`)
    }
  }
  const existingCarriers = (session.getBook().names ?? []).filter(isSystemCarrierName)
  return [...checked, ...existingCarriers]
}

function usedRangeString(session: Session, sheetName: string): string | null {
  const extent = session.getUsedRange(sheetName)
  if (extent.rows === 0 || extent.columns === 0) return null
  return `A1:${colLetters(extent.columns)}${extent.rows}`
}

function usedRangeFromSheet(sheet: SheetInput, resCells: Record<string, CellResult>): string | null {
  let maxRow = 0
  let maxCol = 0
  const reach = (row: number, col: number) => {
    if (row > maxRow) maxRow = row
    if (col > maxCol) maxCol = col
  }
  for (const [addr, info] of Object.entries(resCells)) {
    const pos = parseCell(addr)
    if (pos) reach(pos.row, pos.col)
    if (info.spill !== undefined) {
      const r = parseRange(info.spill)
      if (r) reach(r.bottom, r.right)
    }
  }
  for (const addr of Object.keys(sheet.cells)) {
    const pos = parseCell(addr)
    if (pos) reach(pos.row, pos.col)
  }
  for (const m of sheet.merges ?? []) {
    const r = parseRange(m)
    if (r) reach(r.bottom, r.right)
  }
  for (const t of sheet.tables ?? []) {
    const r = parseRange(t.range)
    if (r) reach(r.bottom, r.right)
  }
  const looked = layerOf(sheet)?.bounds()
  if (looked) reach(looked.r2 + 1, looked.c2 + 1)
  if (maxRow === 0 || maxCol === 0) return null
  return `A1:${colLetters(maxCol)}${maxRow}`
}

function summarizeSheets(book: Book, result: ComputeResult, session?: Session): WorkbookSheetSummary[] {
  const cycleBySheet = new Map<string, Set<string>>()
  for (const d of result.diagnostics) {
    if (d.kind === 'cell' && d.error === 'CYCLE') {
      let set = cycleBySheet.get(d.sheet)
      if (!set) cycleBySheet.set(d.sheet, (set = new Set()))
      set.add(d.cell)
    }
  }
  return book.sheets.map((sheet, idx) => {
    const resCells = result.sheets[idx]?.cells ?? {}
    let cellCount = 0
    let formulaCount = 0
    const errorCells = new Set<string>()
    for (const [addr, c] of Object.entries(resCells)) {
      if (c.value !== null || c.formula !== undefined) cellCount++
      if (c.formula !== undefined) formulaCount++
      if (typeof c.value === 'object' && c.value !== null && 'error' in c.value) errorCells.add(addr)
    }
    const cycleCells = cycleBySheet.get(sheet.name)
    if (cycleCells) {
      for (const addr of cycleCells) errorCells.add(addr)
    }
    return {
      name: sheet.name,
      usedRange: session ? usedRangeString(session, sheet.name) : usedRangeFromSheet(sheet, resCells),
      cellCount,
      formulaCount,
      errorCount: errorCells.size,
      merges: [...(sheet.merges ?? [])],
      tables: (sheet.tables ?? []).map((t) => ({ name: t.name, range: t.range })),
    }
  })
}

function buildInspection(
  base: string,
  encrypted: boolean,
  encryption: EncryptionSummary | null,
  session: Session,
  issues: XlsxIssue[],
): WorkbookInspection {
  const book = session.getBook()
  const result = session.getResult()
  const names = (book.names ?? []).filter((n) => !isSystemCarrierName(n))
  return {
    base,
    encrypted,
    encryption,
    sheets: summarizeSheets(book, result, session),
    names,
    issues,
    diagnostics: result.diagnostics,
  }
}

function validatePatch(patch: WorkbookAgentPatch): void {
  const p = object(patch, 'patch', 'a patch object { base, changes }')
  onlyKeys(p, 'patch', ['base', 'changes'])
  if (typeof p.base !== 'string' || !p.base.length) {
    throw new InputError('patch.base', 'expected a non-empty SHA-256 hex string')
  }
  if (!Array.isArray(p.changes)) {
    throw new InputError('patch.changes', 'expected an array of operations')
  }
  for (let i = 0; i < p.changes.length; i++) {
    const item = p.changes[i]
    if (!item || typeof item !== 'object' || Array.isArray(item)) {
      throw new InputError(`patch.changes[${i}]`, 'expected an operation object')
    }
    const op = (item as { op?: unknown }).op
    if (typeof op !== 'string' || !OPERATION_NAMES.has(op)) {
      throw new InputError(`patch.changes[${i}].op`, `unknown operation ${JSON.stringify(op)}`)
    }
  }
}

function executeOps(
  session: Session,
  ops: readonly WorkbookAgentOp[],
): {
  changes: CellChange[]
  layout: string[]
  moved: AddressMove[]
} {
  const changeMap = new Map<string, CellChange>()
  const layoutSet = new Set<string>()
  const moved: AddressMove[] = []

  const record = (res: { changes: CellChange[]; layout?: string[]; moved?: AddressMove[] }) => {
    for (const c of res.changes) changeMap.set(`${c.sheet}!${c.cell}`, c)
    if (res.layout) for (const s of res.layout) layoutSet.add(s)
    if (res.moved) moved.push(...res.moved)
  }

  let pending: SessionOperation[] = []
  const flushPending = () => {
    if (pending.length === 0) return
    const res = session.applyChanges(pending)
    pending = []
    record(res)
  }

  for (let i = 0; i < ops.length; i++) {
    const op = ops[i]
    if (!op || typeof op !== 'object' || Array.isArray(op)) {
      throw new InputError(`changes[${i}]`, 'expected an operation object')
    }
    if (!OPERATION_NAMES.has(op.op)) {
      throw new InputError(`changes[${i}].op`, `unknown operation ${JSON.stringify(op.op)}`)
    }
    if (SESSION_OP_NAMES.has(op.op)) {
      if (op.op === 'setNames') {
        onlyKeys(op as unknown as Record<string, unknown>, `changes[${i}]`, ['op', 'names'])
        pending.push({ op: 'setNames', names: mergeNamesPreservingCarriers(session, (op as { names?: unknown }).names, `changes[${i}].names`) })
      } else if (op.op === 'setLayout') {
        onlyKeys(op as unknown as Record<string, unknown>, `changes[${i}]`, ['op', 'edits'])
        const edits = array((op as { edits?: unknown }).edits, `changes[${i}].edits`, 'an array of layout edits')
        if (edits.some((e) => isObject(e) && 'fit' in e)) {
          for (const edit of edits) {
            if (isObject(edit) && 'fit' in edit) {
              flushPending()
              record(session.setLayout([edit as unknown as LayoutEdit]))
            } else {
              pending.push({ op: 'setLayout', edits: [edit as unknown as LayoutEdit] })
            }
          }
        } else {
          pending.push(op as SessionOperation)
        }
      } else {
        pending.push(op as SessionOperation)
      }
      continue
    }
    flushPending()
    const res = session.editStructure(op as StructureOp)
    if (!res.ok) {
      throw new InputError(`changes[${i}]`, `${op.op} refused (${res.code}): ${res.message}`)
    }
    record(res)
  }
  flushPending()

  return {
    changes: [...changeMap.values()],
    layout: [...layoutSet],
    moved,
  }
}

interface OpenedWorkbook {
  base: string
  inputBytes: Uint8Array
  plainBytes: Uint8Array
  encrypted: boolean
  encryption: EncryptionSummary | null
  read: Awaited<ReturnType<typeof openKept>>
  session: Session
}

async function openWorkbookInternal(
  data: Uint8Array | ArrayBuffer,
  options?: WorkbookAgentOpenOptions,
  allowLocked = false,
): Promise<OpenedWorkbook | { base: string; encrypted: true; encryption: EncryptionSummary }> {
  const inputBytes = fileBytes(data).slice()
  const base = await sha256Hex(inputBytes)
  const encrypted = isEncryptedWorkbook(inputBytes)
  const encryption = encrypted ? inspectWorkbookEncryption(inputBytes, options?.cryptoLimits) : null

  let plainBytes: Uint8Array = inputBytes
  if (encrypted) {
    if (options?.password === undefined) {
      if (allowLocked) return { base, encrypted: true, encryption: encryption! }
      throw new InputError('options.password', 'password is required to open an encrypted workbook')
    }
    plainBytes = await decryptWorkbook(inputBytes, {
      password: options.password,
      ...(options.cryptoLimits !== undefined ? { limits: options.cryptoLimits } : {}),
      ...(options.skipIntegrityCheck !== undefined ? { skipIntegrityCheck: options.skipIntegrityCheck } : {}),
    })
  }

  const readOpts = {
    ...(options?.limits !== undefined ? { limits: options.limits } : {}),
    ...(options?.locale !== undefined ? { locale: options.locale } : {}),
  }
  const read = await openKept(plainBytes, Object.keys(readOpts).length ? readOpts : undefined)
  const session = createSession(read.book, {
    cached: read.cached,
    undo: { depth: 0 },
    ...(options?.clock !== undefined ? { clock: options.clock } : {}),
    ...(options?.calcLimits !== undefined ? { limits: options.calcLimits } : {}),
  })
  return { base, inputBytes, plainBytes, encrypted, encryption, read, session }
}

function readRangeFromSession(
  base: string,
  session: Session,
  target: ReadWorkbookRangeTarget,
  revision?: number,
): WorkbookRangeResult {
  const t = object(target, 'target', '{ sheet, range?, ... }')
  onlyOptions(t, 'target', TARGET_KEYS)
  const sheet = checkString(t.sheet, 'target.sheet')
  if (t.range !== undefined) checkString(t.range, 'target.range')
  const range = (t.range as string | undefined) ?? usedRangeString(session, sheet) ?? 'A1:A1'
  const opts = {
    ...(t.maxCells !== undefined ? { maxCells: t.maxCells as number } : {}),
    ...(t.cursor !== undefined ? { cursor: t.cursor as string } : {}),
    ...(t.count !== undefined ? { count: t.count as boolean } : {}),
    ...(t.fields !== undefined ? { fields: t.fields as CellReadField[] } : {}),
    ...(t.rows !== undefined ? { rows: t.rows as number[] } : {}),
  }
  const res = session.readCells([{ sheet, range }], Object.keys(opts).length ? opts : undefined)
  return {
    base,
    sheet,
    range,
    revision: revision ?? res.revision,
    clock: res.clock,
    truncated: res.truncated,
    ...(res.cursor !== undefined ? { cursor: res.cursor } : {}),
    ...(res.total !== undefined ? { total: res.total } : {}),
    cells: res.cells,
  }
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
  const ranges: RangeRef[] = q.ranges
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

async function saveSessionBytes(
  plainBytes: Uint8Array,
  inputBase: string,
  sourceEncrypted: boolean,
  readIssues: readonly XlsxIssue[],
  session: Session,
  passwordPath: string,
  options?: {
    writeValues?: boolean
    fallbackRewrite?: boolean
    savePassword?: string
    allowDecryptSave?: boolean
    encryptOptions?: Omit<EncryptOptions, 'password'>
    limits?: XlsxLimits
    locale?: string | Locale
  },
): Promise<WorkbookEditResult> {
  if (sourceEncrypted && options?.savePassword === undefined && options?.allowDecryptSave !== true) {
    throw new InputError(passwordPath, 'workbook is encrypted; provide a save password or set allowDecryptSave: true to save unencrypted')
  }

  const book = session.getBook()
  const result = session.getResult()
  const snapshot = { book, result }
  const writeValues = options?.writeValues ?? true
  const fallbackRewrite = options?.fallbackRewrite ?? false

  let strategy: 'keep' | 'rewrite' = 'keep'
  let written: Awaited<ReturnType<typeof writeKept>>
  try {
    written = await writeKept(plainBytes, snapshot, {
      values: 'require',
      writeValues,
      ...(options?.limits !== undefined ? { limits: options.limits } : {}),
      ...(options?.locale !== undefined ? { locale: options.locale } : {}),
    })
  } catch (err) {
    if (fallbackRewrite && err instanceof KeptRefusal) {
      strategy = 'rewrite'
      written = await writeXlsx(snapshot, {
        values: 'require',
        ...(options?.locale !== undefined ? { locale: options.locale } : {}),
      })
    } else {
      throw err
    }
  }

  let outBytes = written.data
  if (options?.savePassword !== undefined) {
    outBytes = await encryptWorkbook(outBytes, {
      ...(options.encryptOptions ?? {}),
      password: options.savePassword,
    })
  }

  const outBase = await sha256Hex(outBytes)
  return {
    bytes: outBytes,
    base: outBase,
    changed: outBase !== inputBase,
    strategy,
    issues: [...readIssues, ...written.issues],
    diagnostics: result.diagnostics,
    summary: summarizeSheets(book, result, session),
  }
}

/** Returns the catalog of supported workbook agent operations and their summaries. */
export const getWorkbookOperations = /* @__PURE__ */ strict(function getWorkbookOperations(): readonly WorkbookOperationInfo[] {
  return OPERATIONS.map((o) => ({ name: o.name, summary: o.summary }))
}, 'getWorkbookOperations', 0)

/** Returns a JSON Schema 2020-12 document for `{ base, changes }`, optionally filtered to a subset of operation names. */
export const getWorkbookPatchSchema = /* @__PURE__ */ strict(function getWorkbookPatchSchema(names?: readonly string[]): Record<string, unknown> {
  let selected: WorkbookAgentOpName[]
  if (names === undefined) {
    selected = OPERATIONS.map((o) => o.name)
  } else {
    if (!Array.isArray(names) || names.length === 0) {
      throw new InputError('names', 'expected a non-empty array of operation names')
    }
    const seen = new Set<WorkbookAgentOpName>()
    selected = []
    for (let i = 0; i < names.length; i++) {
      const name = names[i]
      if (typeof name !== 'string' || !OPERATION_NAMES.has(name)) {
        throw new InputError(`names[${i}]`, `unknown workbook operation ${JSON.stringify(name)}`)
      }
      const typed = name as WorkbookAgentOpName
      if (!seen.has(typed)) {
        seen.add(typed)
        selected.push(typed)
      }
    }
  }

  const defs: Record<string, unknown> = {}
  for (const name of selected) defs[name] = OP_SCHEMAS[name]

  return {
    $schema: 'https://json-schema.org/draft/2020-12/schema',
    title: 'WorkbookAgentPatch',
    type: 'object',
    properties: {
      base: {
        type: 'string',
        pattern: '^[0-9a-f]{64}$',
        description: 'SHA-256 hex digest of the workbook bytes being edited.',
      },
      changes: {
        type: 'array',
        items: {
          oneOf: selected.map((name) => ({ $ref: `#/$defs/${name}` })),
        },
      },
    },
    required: ['base', 'changes'],
    additionalProperties: false,
    $defs: defs,
  }
}, 'getWorkbookPatchSchema', 1)

/** Creates a new `.xlsx` workbook (optionally encrypted) with computed cached formula values. */
export const createWorkbook = /* @__PURE__ */ strict(async function createWorkbook(options?: CreateWorkbookOptions): Promise<Uint8Array> {
  const o = checkCreateOptions(options)
  const book: BookInput = {
    sheets: o.sheets && o.sheets.length > 0 ? o.sheets : [{ name: 'Sheet1', cells: {} }],
    ...(o.names !== undefined ? { names: o.names } : {}),
    ...(o.styles !== undefined ? { styles: o.styles } : {}),
    ...(o.locale !== undefined ? { locale: o.locale } : {}),
    ...(o.dateSystem !== undefined ? { dateSystem: o.dateSystem } : {}),
    ...(o.activeSheet !== undefined ? { activeSheet: o.activeSheet } : {}),
    ...(o.font !== undefined ? { font: o.font } : {}),
  }
  const computeOpts = {
    ...(o.clock !== undefined ? { clock: o.clock } : {}),
    ...(o.calcLimits !== undefined ? { limits: o.calcLimits } : {}),
  }
  const result = compute(book, Object.keys(computeOpts).length ? computeOpts : undefined)
  const written = await writeXlsx(
    { book, result },
    {
      values: 'require',
      ...(o.locale !== undefined ? { locale: o.locale } : {}),
    },
  )
  if (o.password !== undefined) {
    return encryptWorkbook(written.data, {
      ...(o.encryptOptions ?? {}),
      password: o.password,
    })
  }
  return written.data
}, 'createWorkbook', 1)

/** Inspects a workbook's SHA-256 base, encryption status, sheets, user names, issues, and diagnostics. */
export const inspectWorkbook = /* @__PURE__ */ strict(async function inspectWorkbook(
  data: Uint8Array | ArrayBuffer,
  options?: InspectWorkbookOptions,
): Promise<WorkbookInspection> {
  const checked = checkOpenOptions(options)
  const opened = await openWorkbookInternal(data, checked, true)
  if (!('session' in opened)) {
    return {
      base: opened.base,
      encrypted: true,
      encryption: opened.encryption,
      sheets: [],
      names: [],
      issues: [],
      diagnostics: [],
    }
  }
  try {
    return buildInspection(opened.base, opened.encrypted, opened.encryption, opened.session, opened.read.issues)
  } finally {
    opened.session.close()
  }
}, 'inspectWorkbook', 2)

/** Reads a paginated range of cells from a workbook. */
export const readWorkbookRange = /* @__PURE__ */ strict(async function readWorkbookRange(
  data: Uint8Array | ArrayBuffer,
  target: ReadWorkbookRangeTarget,
  options?: WorkbookAgentOpenOptions,
): Promise<WorkbookRangeResult> {
  const checked = checkOpenOptions(options)
  const opened = (await openWorkbookInternal(data, checked, false)) as OpenedWorkbook
  try {
    return readRangeFromSession(opened.base, opened.session, target)
  } finally {
    opened.session.close()
  }
}, 'readWorkbookRange', 3)

/** Searches cells in a workbook with optional wildcard, case, and range filters. */
export const searchWorkbook = /* @__PURE__ */ strict(async function searchWorkbook(
  data: Uint8Array | ArrayBuffer,
  query: SearchWorkbookQuery,
  options?: WorkbookAgentOpenOptions,
): Promise<WorkbookSearchResult> {
  const checked = checkOpenOptions(options)
  const opened = (await openWorkbookInternal(data, checked, false)) as OpenedWorkbook
  try {
    return searchInSession(opened.base, opened.session, query)
  } finally {
    opened.session.close()
  }
}, 'searchWorkbook', 3)

/** Previews the effects of a patch in memory without writing a ZIP file. */
export const previewWorkbookEdit = /* @__PURE__ */ strict(async function previewWorkbookEdit(
  data: Uint8Array | ArrayBuffer,
  patch: WorkbookAgentPatch,
  options?: WorkbookAgentOpenOptions,
): Promise<WorkbookEditPreview> {
  validatePatch(patch)
  const checked = checkOpenOptions(options)
  const opened = (await openWorkbookInternal(data, checked, false)) as OpenedWorkbook
  try {
    if (patch.base !== opened.base) {
      throw new InputError('patch.base', `stale base: expected ${opened.base}, got ${patch.base}`)
    }
    const beforeSheets = opened.session.getBook().sheets.map((s) => s.name)
    const applied = executeOps(opened.session, patch.changes)
    const afterBook = opened.session.getBook()
    const afterResult = opened.session.getResult()
    const maxChanges = 1000
    const truncated = applied.changes.length > maxChanges
    return {
      base: opened.base,
      changes: truncated ? applied.changes.slice(0, maxChanges) : applied.changes,
      totalChanges: applied.changes.length,
      truncated,
      beforeSheets,
      afterSheets: afterBook.sheets.map((s) => s.name),
      layout: applied.layout,
      moved: applied.moved,
      diagnostics: afterResult.diagnostics,
      issues: opened.read.issues,
      summary: summarizeSheets(afterBook, afterResult, opened.session),
    }
  } finally {
    opened.session.close()
  }
}, 'previewWorkbookEdit', 3)

/** Applies a patch atomically over the workbook bytes using `writeKept` (or optional `writeXlsx` fallback). */
export const editWorkbook = /* @__PURE__ */ strict(async function editWorkbook(
  data: Uint8Array | ArrayBuffer,
  patch: WorkbookAgentPatch,
  options?: EditWorkbookOptions,
): Promise<WorkbookEditResult> {
  validatePatch(patch)
  const checked = checkEditOptions(options)
  const opened = (await openWorkbookInternal(data, checked, false)) as OpenedWorkbook
  try {
    if (patch.base !== opened.base) {
      throw new InputError('patch.base', `stale base: expected ${opened.base}, got ${patch.base}`)
    }
    if (opened.encrypted && checked.savePassword === undefined && checked.allowDecryptSave !== true) {
      throw new InputError('options.savePassword', 'workbook is encrypted; provide a save password or set allowDecryptSave: true to save unencrypted')
    }
    executeOps(opened.session, patch.changes)
    return await saveSessionBytes(opened.plainBytes, opened.base, opened.encrypted, opened.read.issues, opened.session, 'options.savePassword', checked)
  } finally {
    opened.session.close()
  }
}, 'editWorkbook', 3)

interface VerifiedSide {
  read: XlsxRead
  result: ComputeResult
  sheets: WorkbookSheetSummary[]
}

async function openForVerify(
  bytes: Uint8Array,
  encrypted: boolean,
  password: string | undefined,
  options: VerifyWorkbookOptions,
  clock: Clock,
): Promise<VerifiedSide> {
  let plainBytes: Uint8Array = bytes
  if (encrypted) {
    if (password === undefined) {
      throw new InputError('options.password', 'password is required to open an encrypted workbook')
    }
    plainBytes = await decryptWorkbook(bytes, {
      password,
      ...(options.cryptoLimits !== undefined ? { limits: options.cryptoLimits } : {}),
      ...(options.skipIntegrityCheck !== undefined ? { skipIntegrityCheck: options.skipIntegrityCheck } : {}),
    })
  }
  const readOpts = {
    ...(options.limits !== undefined ? { limits: options.limits } : {}),
    ...(options.locale !== undefined ? { locale: options.locale } : {}),
  }
  const read = await readXlsx(plainBytes, Object.keys(readOpts).length ? readOpts : undefined)
  const result = compute(read.book, {
    clock,
    cached: read.cached,
    ...(options.calcLimits !== undefined ? { limits: options.calcLimits } : {}),
  })
  return {
    read,
    result,
    sheets: summarizeSheets(read.book, result),
  }
}

/** Reopens both before and after workbooks, recomputes them, and reports new formula errors, cached mismatches, and issues. */
export const verifyWorkbookEdit = /* @__PURE__ */ strict(async function verifyWorkbookEdit(
  beforeData: Uint8Array | ArrayBuffer,
  afterData: Uint8Array | ArrayBuffer,
  options?: VerifyWorkbookOptions,
): Promise<WorkbookVerifyResult> {
  const checked = checkVerifyOptions(options)
  const beforeBytes = fileBytes(beforeData).slice()
  const afterBytes = fileBytes(afterData).slice()
  const clock = checked.clock ?? { now: '2026-01-01T00:00:00Z', seed: 1 }

  const beforeBase = await sha256Hex(beforeBytes)
  const afterBase = await sha256Hex(afterBytes)
  const beforeEncrypted = isEncryptedWorkbook(beforeBytes)
  const afterEncrypted = isEncryptedWorkbook(afterBytes)

  const verifyDiagnostics: WorkbookVerifyDiagnostic[] = []
  if (checked.afterPassword !== undefined && !afterEncrypted) {
    verifyDiagnostics.push({
      kind: 'verify',
      side: 'after',
      code: 'unencrypted_after',
      message: 'afterPassword was provided, but afterData is not encrypted',
    })
  }

  let beforeSide: VerifiedSide | undefined
  try {
    beforeSide = await openForVerify(beforeBytes, beforeEncrypted, checked.beforePassword ?? checked.password, checked, clock)
  } catch (err) {
    verifyDiagnostics.push({
      kind: 'verify',
      side: 'before',
      code: 'open_failed',
      message: err instanceof Error ? err.message : String(err),
    })
  }

  let afterSide: VerifiedSide | undefined
  try {
    afterSide = await openForVerify(afterBytes, afterEncrypted, checked.afterPassword ?? checked.password, checked, clock)
  } catch (err) {
    verifyDiagnostics.push({
      kind: 'verify',
      side: 'after',
      code: 'open_failed',
      message: err instanceof Error ? err.message : String(err),
    })
  }

  if (!beforeSide || !afterSide) {
    return {
      ok: false,
      diagnostics: [...verifyDiagnostics, ...(afterSide?.result.diagnostics ?? [])],
      beforeBase,
      afterBase,
      beforeSheets: beforeSide?.sheets ?? [],
      afterSheets: afterSide?.sheets ?? [],
      newErrors: [],
      cachedMismatches: [],
      issues: afterSide?.read.issues ?? [],
      encrypted: {
        before: beforeEncrypted,
        after: afterEncrypted,
      },
    }
  }

  const beforeResult = beforeSide.result
  const afterResult = afterSide.result
  const afterBook = afterSide.read.book

  const beforeErrors = new Map<string, Set<ErrorCode>>()
  const addBeforeError = (key: string, code: ErrorCode) => {
    let set = beforeErrors.get(key)
    if (!set) beforeErrors.set(key, (set = new Set()))
    set.add(code)
  }
  for (const sheet of beforeResult.sheets) {
    for (const [cell, info] of Object.entries(sheet.cells)) {
      if (typeof info.value === 'object' && info.value !== null && 'error' in info.value) {
        addBeforeError(`${sheet.name}!${cell}`, info.value.error)
      }
    }
  }
  for (const d of beforeResult.diagnostics) {
    if (d.kind === 'cell' && d.error === 'CYCLE') {
      addBeforeError(`${d.sheet}!${d.cell}`, 'CYCLE')
    }
  }

  const newErrors: WorkbookFormulaError[] = []
  const reportedErrors = new Set<string>()
  const afterSheetMap = new Map(afterResult.sheets.map((s) => [s.name, s]))

  for (const sheet of afterResult.sheets) {
    for (const [cell, info] of Object.entries(sheet.cells)) {
      if (typeof info.value === 'object' && info.value !== null && 'error' in info.value) {
        const code = info.value.error
        const key = `${sheet.name}!${cell}`
        if (!beforeErrors.get(key)?.has(code)) {
          reportedErrors.add(`${key}:${code}`)
          newErrors.push({
            sheet: sheet.name,
            cell,
            code,
            error: errorText(code, checked.locale),
            ...(info.formula !== undefined ? { formula: info.formula } : {}),
          })
        }
      }
    }
  }
  for (const d of afterResult.diagnostics) {
    if (d.kind === 'cell' && d.error === 'CYCLE') {
      const key = `${d.sheet}!${d.cell}`
      if (!beforeErrors.get(key)?.has('CYCLE') && !reportedErrors.has(`${key}:CYCLE`)) {
        reportedErrors.add(`${key}:CYCLE`)
        const formula = afterSheetMap.get(d.sheet)?.cells[d.cell]?.formula
        newErrors.push({
          sheet: d.sheet,
          cell: d.cell,
          code: 'CYCLE',
          error: errorText('CYCLE', checked.locale),
          ...(formula !== undefined ? { formula } : {}),
        })
      }
    }
  }

  const cachedMismatches: WorkbookCachedMismatch[] = []
  const cachedBySheet = new Map(afterSide.read.cached.sheets.map((s) => [s.name, s.cells]))
  const checkedCached = new Set<string>()

  for (let i = 0; i < afterResult.sheets.length; i++) {
    const computedSheet = afterResult.sheets[i]
    const bookSheet = afterBook.sheets[i]
    const cachedCells = cachedBySheet.get(computedSheet.name)
    for (const [cell, computedInfo] of Object.entries(computedSheet.cells)) {
      const isFormulaOrSpill =
        computedInfo.formula !== undefined ||
        computedInfo.spillOf !== undefined ||
        bookSheet?.cells[cell]?.formula !== undefined
      if (!isFormulaOrSpill) continue
      const key = `${computedSheet.name}!${cell}`
      checkedCached.add(key)
      const cachedEntry = cachedCells?.[cell]
      const cachedVal: CellValue = cachedEntry !== undefined ? cachedEntry.value : null
      if (!sameValue(cachedVal, computedInfo.value)) {
        cachedMismatches.push({
          sheet: computedSheet.name,
          cell,
          cached: cachedVal,
          computed: computedInfo.value,
        })
      }
    }
  }

  for (const cachedSheet of afterSide.read.cached.sheets) {
    const computedSheet = afterSheetMap.get(cachedSheet.name)
    if (!computedSheet) continue
    for (const [cell, cachedInfo] of Object.entries(cachedSheet.cells)) {
      const key = `${cachedSheet.name}!${cell}`
      if (checkedCached.has(key)) continue
      const computedVal = computedSheet.cells[cell]?.value ?? null
      if (!sameValue(cachedInfo.value, computedVal)) {
        cachedMismatches.push({
          sheet: cachedSheet.name,
          cell,
          cached: cachedInfo.value,
          computed: computedVal,
        })
      }
    }
  }

  return {
    ok: verifyDiagnostics.length === 0 && newErrors.length === 0 && cachedMismatches.length === 0,
    diagnostics: [...verifyDiagnostics, ...afterResult.diagnostics],
    beforeBase,
    afterBase,
    beforeSheets: beforeSide.sheets,
    afterSheets: afterSide.sheets,
    newErrors,
    cachedMismatches,
    issues: afterSide.read.issues,
    encrypted: {
      before: beforeEncrypted,
      after: afterEncrypted,
    },
  }
}, 'verifyWorkbookEdit', 3)

/** Opens a stateful workbook agent session with undo/redo, inspection, search, range reads, and saving. */
export const openWorkbookAgentSession = /* @__PURE__ */ strict(async function openWorkbookAgentSession(
  data: Uint8Array | ArrayBuffer,
  options?: WorkbookAgentOpenOptions,
): Promise<WorkbookAgentSession> {
  const checked = checkOpenOptions(options)
  const opened = (await openWorkbookInternal(data, checked, false)) as OpenedWorkbook
  const { plainBytes, base, encrypted, encryption, read } = opened
  let session = opened.session
  let closed = false
  let revision = 0
  const undoStack: { book: BookInput; clock: Clock }[] = []
  const redoStack: { book: BookInput; clock: Clock }[] = []

  const assertOpen = () => {
    if (closed) throw new CalcError('closed', 'the session is closed')
  }

  const reopenSession = (book: BookInput, clock: Clock) => {
    const next = createSession(book, {
      clock,
      undo: { depth: 0 },
      ...(checked.calcLimits !== undefined ? { limits: checked.calcLimits } : {}),
    })
    session.close()
    session = next
  }

  const agentSession: WorkbookAgentSession = {
    get revision(): number {
      return revision
    },
    get base(): string {
      return base
    },
    inspect(): WorkbookInspection {
      assertOpen()
      return buildInspection(base, encrypted, encryption, session, read.issues)
    },
    readRange(target: ReadWorkbookRangeTarget): WorkbookRangeResult {
      assertOpen()
      return readRangeFromSession(base, session, target, revision)
    },
    search(query: SearchWorkbookQuery): WorkbookSearchResult {
      assertOpen()
      return searchInSession(base, session, query, revision)
    },
    applyChanges(ops: WorkbookAgentOp[], applyOpts?: EditOptions): WorkbookAgentApplyResult {
      assertOpen()
      checkBase(applyOpts, revision, [], 'options')
      if (!Array.isArray(ops)) {
        throw new InputError('ops', 'expected an array of operations')
      }
      if (ops.length === 0) {
        return {
          revision,
          changes: [],
          layout: [],
          moved: [],
          diagnostics: session.getResult().diagnostics,
        }
      }
      const beforeBook = run(snapshotBook(session.getBook()))
      const beforeClock = session.clock
      let res: ReturnType<typeof executeOps>
      try {
        res = executeOps(session, ops)
      } catch (err) {
        reopenSession(beforeBook, beforeClock)
        throw err
      }
      undoStack.push({ book: beforeBook, clock: beforeClock })
      redoStack.length = 0
      revision++
      return {
        revision,
        changes: res.changes,
        layout: res.layout,
        moved: res.moved,
        diagnostics: session.getResult().diagnostics,
      }
    },
    undo(): boolean {
      assertOpen()
      const prev = undoStack.pop()
      if (!prev) return false
      const current = { book: run(snapshotBook(session.getBook())), clock: session.clock }
      reopenSession(prev.book, prev.clock)
      redoStack.push(current)
      revision++
      return true
    },
    redo(): boolean {
      assertOpen()
      const next = redoStack.pop()
      if (!next) return false
      const current = { book: run(snapshotBook(session.getBook())), clock: session.clock }
      reopenSession(next.book, next.clock)
      undoStack.push(current)
      revision++
      return true
    },
    async save(saveOpts?: WorkbookAgentSaveOptions): Promise<WorkbookEditResult> {
      assertOpen()
      const checkedSave = checkSaveOptions(saveOpts)
      return saveSessionBytes(plainBytes, base, encrypted, read.issues, session, 'options.password', {
        ...(checkedSave.writeValues !== undefined ? { writeValues: checkedSave.writeValues } : {}),
        ...(checkedSave.fallbackRewrite !== undefined ? { fallbackRewrite: checkedSave.fallbackRewrite } : {}),
        ...(checkedSave.password !== undefined ? { savePassword: checkedSave.password } : {}),
        ...(checkedSave.allowDecryptSave !== undefined ? { allowDecryptSave: checkedSave.allowDecryptSave } : {}),
        ...(checkedSave.encryptOptions !== undefined ? { encryptOptions: checkedSave.encryptOptions } : {}),
        ...(checked.limits !== undefined ? { limits: checked.limits } : {}),
        ...(checked.locale !== undefined ? { locale: checked.locale } : {}),
      })
    },
    close(): void {
      if (closed) return
      closed = true
      undoStack.length = 0
      redoStack.length = 0
      session.close()
    },
  }

  return strictMethods(agentSession)
}, 'openWorkbookAgentSession', 2)
