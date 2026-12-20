/**
 * Patch operations for `xlcalc/agent`: operation catalog, Draft 2020-12 JSON Schema builder,
 * strict input validation, and execution against an `xlcalc` `Session`.
 */
import type {
  AddressMove,
  CellEdit,
  CellFields,
  CellInput,
  CellLink,
  CellNote,
  CellPatch,
  CellRef,
  CellReplace,
  ClearKind,
  Color,
  ColumnInput,
  ConditionalFormat,
  DataValidation,
  FillType,
  FilterSort,
  LayoutEdit,
  LinePatch,
  NameInput,
  NumberFormat,
  PasteKind,
  PatchFields,
  RangeRef,
  RowInput,
  Scalar,
  Session,
  StylePatch,
  TableInput,
} from './contract.js'
import { cellAddress, parseCell, parseRange, rangeAddress } from './a1.js'
import { caseKey } from './collate.js'
import { InputError, what } from './input-error.js'
import { array, checkBoolean, checkNumber, checkOneOf, checkString, isObject, object, onlyKeys, onlyOptions } from './input/basic.js'
import { MAX_COLS, MAX_ROWS } from './model.js'
import { renaming, rewriteFormula, sheetNames } from './structure/rewrite.js'
import { tableAt, tablesOf, type Table } from './tables/model.js'
import { rewriteTableRefs } from './tables/rewrite.js'
import { CARRIER_PREFIX } from './xlsx/write/book.js'

/** Structured error codes thrown by `xlcalc/agent`. */
export type AgentErrorCode =
  | 'STALE_BASE'
  | 'PASSWORD_REQUIRED'
  | 'OPERATION_FAILED'
  | 'SHEET_NOT_FOUND'
  | 'RANGE_TOO_LARGE'
  | 'SESSION_CLOSED'

/** Error raised by `xlcalc/agent` for optimistic concurrency mismatches, refused operations, missing passwords, range limits, or closed sessions. */
export class AgentError extends Error {
  override readonly name = 'AgentError'
  /** Machine-readable failure code. */
  readonly code: AgentErrorCode
  /** Zero-based index of the failing operation in a batch, when applicable. */
  readonly operationIndex?: number
  /** Discriminant (`op`) of the failing operation, when applicable. */
  readonly operation?: string
  /** Underlying structure refusal code, when an operation was rejected by Excel rules. */
  readonly refusalCode?: string

  constructor(
    code: AgentErrorCode,
    message: string,
    details?: { operationIndex?: number; operation?: string; refusalCode?: string },
  ) {
    super(message)
    this.code = code
    if (details?.operationIndex !== undefined) this.operationIndex = details.operationIndex
    if (details?.operation !== undefined) this.operation = details.operation
    if (details?.refusalCode !== undefined) this.refusalCode = details.refusalCode
  }
}

/** Category grouping for workbook patch operations. */
export type WorkbookOperationCategory =
  | 'cells'
  | 'ranges'
  | 'sheets'
  | 'rowsColumns'
  | 'layout'
  | 'tables'
  | 'names'
  | 'rules'

/** One cell entry for `setCell` or `setCells`. */
export interface WorkbookCellPatchInput {
  /** Target sheet name (case-insensitive). */
  sheet: string
  /** Target cell address in A1 notation (`B2`). */
  cell: string
  /** Scalar value or ISO date `{ date: 'YYYY-MM-DD' }`; `null` clears the content. */
  value?: Scalar | { date: string }
  /** Formula text (with or without leading `=`); `null` removes the formula. */
  formula?: string | null
  /** Number format code or built-in format index; `null` removes the cell's own number format. */
  numberFormat?: NumberFormat | null
  /** Style index or partial style patch merged over the cell's effective style; `null` clears the cell's own style. */
  style?: number | StylePatch | null
  /** Cell note (legacy comment); `null` removes the note. */
  note?: CellNote | null
  /** Cell hyperlink; `null` removes the hyperlink. */
  link?: CellLink | null
}

/** One entry in a 2D matrix passed to `setRange` or `createWorkbook`. */
export type WorkbookMatrixCell =
  | Scalar
  | { date: string }
  | {
      value?: Scalar | { date: string }
      formula?: string | null
      numberFormat?: NumberFormat | null
      style?: number | StylePatch | null
      note?: CellNote | null
      link?: CellLink | null
    }

/** Union of all patch operations supported by `xlcalc/agent`. */
export type WorkbookPatchOp =
  | ({ op: 'setCell' } & WorkbookCellPatchInput)
  | { op: 'setCells'; edits: WorkbookCellPatchInput[] }
  | { op: 'setRange'; sheet: string; cell: string; values: WorkbookMatrixCell[][]; interpretFormulas?: boolean }
  | { op: 'clearRange'; sheet: string; range: string; what?: ClearKind }
  | { op: 'formatRange'; sheet: string; range: string; style?: number | StylePatch | null; numberFormat?: NumberFormat | null; note?: CellNote | null; link?: CellLink | null }
  | { op: 'copyRange'; from: RangeRef; to: RangeRef; paste?: PasteKind; transpose?: boolean; skipBlanks?: boolean }
  | { op: 'moveRange'; from: RangeRef; to: CellRef }
  | { op: 'fillRange'; sheet: string; range: string; to: string; type?: FillType }
  | { op: 'replaceText'; sheet: string; range?: string; query: string; replacement: string; caseSensitive?: boolean; wholeCell?: boolean; wildcards?: boolean }
  | { op: 'addSheet'; name: string; before?: string }
  | { op: 'renameSheet'; sheet: string; name: string }
  | { op: 'deleteSheet'; sheet: string }
  | { op: 'copySheet'; sheet: string; name: string; before?: string }
  | { op: 'moveSheet'; sheet: string; before?: string }
  | { op: 'hideSheet'; sheet: string; very?: boolean }
  | { op: 'unhideSheet'; sheet: string }
  | { op: 'insertRows'; sheet: string; row: number; count?: number }
  | { op: 'deleteRows'; sheet: string; row: number; count?: number }
  | { op: 'insertColumns'; sheet: string; column: string; count?: number }
  | { op: 'deleteColumns'; sheet: string; column: string; count?: number }
  | { op: 'setColumns'; sheet: string; columns: string; width?: number | null; hidden?: boolean | null; style?: number | null; numberFormat?: NumberFormat | null; fit?: boolean }
  | { op: 'setRows'; sheet: string; rows: string; height?: number | null; hidden?: boolean | null; style?: number | null; numberFormat?: NumberFormat | null; fit?: boolean }
  | { op: 'mergeCells'; sheet: string; range: string; across?: boolean; center?: boolean }
  | { op: 'unmergeCells'; sheet: string; range: string }
  | { op: 'setFrozenPanes'; sheet: string; rows?: number; columns?: number; clear?: boolean }
  | { op: 'setAutoFilter'; sheet: string; range?: string; clear?: boolean }
  | { op: 'sortRange'; sheet: string; sort: FilterSort }
  | { op: 'setSheetTabColor'; sheet: string; color: Color | null }
  | { op: 'addTable'; sheet: string; table: TableInput }
  | { op: 'renameTable'; table: string; name: string }
  | { op: 'deleteTable'; table: string }
  | { op: 'convertTable'; table: string }
  | { op: 'defineName'; name: string; ref: string; scope?: string; hidden?: boolean }
  | { op: 'deleteName'; name: string; scope?: string }
  | { op: 'setValidations'; sheet: string; validations: DataValidation[] }
  | { op: 'setConditionalFormats'; sheet: string; conditionalFormats: ConditionalFormat[] }

/** Discriminant names of all supported workbook patch operations. */
export type WorkbookPatchOpName = WorkbookPatchOp['op']

/** Metadata entry returned by `getWorkbookOperations`. */
export interface WorkbookOperationSpec {
  /** Operation discriminant (`op`). */
  name: WorkbookPatchOpName
  /** Functional category. */
  category: WorkbookOperationCategory
  /** Short description of the operation's effect. */
  description: string
  /** Whether the operation alters sheets, rows, columns, merges, or tables. */
  mutatesStructure: boolean
  /** Required field names (excluding `op`). */
  required: string[]
  /** Optional field names. */
  optional: string[]
}

/** Options accepted by `getWorkbookPatchSchema`. */
export interface WorkbookPatchSchemaOptions {
  /** Restrict the returned schema to a subset of operation names. */
  names?: readonly WorkbookPatchOpName[]
}

/** Draft 2020-12 JSON Schema describing an array of workbook patch operations. */
export interface WorkbookPatchSchema {
  $schema: string
  title: string
  description: string
  type: 'array'
  items: { oneOf: Record<string, unknown>[] }
  $defs: Record<string, Record<string, unknown>>
}

const OPERATION_SPECS: readonly WorkbookOperationSpec[] = [
  { name: 'setCell', category: 'cells', description: 'Set a single cell value, formula, number format, style, note, or hyperlink.', mutatesStructure: false, required: ['sheet', 'cell'], optional: ['value', 'formula', 'numberFormat', 'style', 'note', 'link'] },
  { name: 'setCells', category: 'cells', description: 'Set values, formulas, or formatting on multiple cells in one batch.', mutatesStructure: false, required: ['edits'], optional: [] },
  { name: 'setRange', category: 'ranges', description: 'Write a 2D matrix of values, formulas, or cell objects starting at a top-left cell.', mutatesStructure: false, required: ['sheet', 'cell', 'values'], optional: ['interpretFormulas'] },
  { name: 'clearRange', category: 'ranges', description: 'Clear contents, formats, or both over a cell range.', mutatesStructure: false, required: ['sheet', 'range'], optional: ['what'] },
  { name: 'formatRange', category: 'ranges', description: 'Apply style, number format, note, or hyperlink formatting to a range without altering values or formulas.', mutatesStructure: false, required: ['sheet', 'range'], optional: ['style', 'numberFormat', 'note', 'link'] },
  { name: 'copyRange', category: 'ranges', description: 'Copy a source range to a destination range with optional Paste Special behavior.', mutatesStructure: true, required: ['from', 'to'], optional: ['paste', 'transpose', 'skipBlanks'] },
  { name: 'moveRange', category: 'ranges', description: 'Cut and paste a source range to a destination top-left cell, updating dependent formulas.', mutatesStructure: true, required: ['from', 'to'], optional: [] },
  { name: 'fillRange', category: 'ranges', description: 'Extend a seed range across a larger target range using Excel AutoFill rules.', mutatesStructure: true, required: ['sheet', 'range', 'to'], optional: ['type'] },
  { name: 'replaceText', category: 'ranges', description: 'Find and replace text across a sheet or range.', mutatesStructure: false, required: ['sheet', 'query', 'replacement'], optional: ['range', 'caseSensitive', 'wholeCell', 'wildcards'] },
  { name: 'addSheet', category: 'sheets', description: 'Insert a new empty worksheet at the end or before an existing sheet.', mutatesStructure: true, required: ['name'], optional: ['before'] },
  { name: 'renameSheet', category: 'sheets', description: 'Rename an existing worksheet and update all formula references to it.', mutatesStructure: true, required: ['sheet', 'name'], optional: [] },
  { name: 'deleteSheet', category: 'sheets', description: 'Delete a worksheet (at least one visible sheet must remain).', mutatesStructure: true, required: ['sheet'], optional: [] },
  { name: 'copySheet', category: 'sheets', description: 'Duplicate a worksheet including its cells, formulas, formatting, and layout.', mutatesStructure: true, required: ['sheet', 'name'], optional: ['before'] },
  { name: 'moveSheet', category: 'sheets', description: 'Move a worksheet to the end or before another sheet.', mutatesStructure: true, required: ['sheet'], optional: ['before'] },
  { name: 'hideSheet', category: 'sheets', description: 'Hide a worksheet (normal hidden or very hidden).', mutatesStructure: true, required: ['sheet'], optional: ['very'] },
  { name: 'unhideSheet', category: 'sheets', description: 'Unhide a hidden or very hidden worksheet.', mutatesStructure: true, required: ['sheet'], optional: [] },
  { name: 'insertRows', category: 'rowsColumns', description: 'Insert one or more rows before a 1-based row index and shift formulas.', mutatesStructure: true, required: ['sheet', 'row'], optional: ['count'] },
  { name: 'deleteRows', category: 'rowsColumns', description: 'Delete one or more rows starting at a 1-based row index and shift formulas.', mutatesStructure: true, required: ['sheet', 'row'], optional: ['count'] },
  { name: 'insertColumns', category: 'rowsColumns', description: 'Insert one or more columns before a column letter and shift formulas.', mutatesStructure: true, required: ['sheet', 'column'], optional: ['count'] },
  { name: 'deleteColumns', category: 'rowsColumns', description: 'Delete one or more columns starting at a column letter and shift formulas.', mutatesStructure: true, required: ['sheet', 'column'], optional: ['count'] },
  { name: 'setColumns', category: 'rowsColumns', description: 'Configure column widths, hidden state, default style/format, or AutoFit.', mutatesStructure: false, required: ['sheet', 'columns'], optional: ['width', 'hidden', 'style', 'numberFormat', 'fit'] },
  { name: 'setRows', category: 'rowsColumns', description: 'Configure row heights, hidden state, default style/format, or AutoFit.', mutatesStructure: false, required: ['sheet', 'rows'], optional: ['height', 'hidden', 'style', 'numberFormat', 'fit'] },
  { name: 'mergeCells', category: 'layout', description: 'Merge a cell range (optionally across each row or centered).', mutatesStructure: true, required: ['sheet', 'range'], optional: ['across', 'center'] },
  { name: 'unmergeCells', category: 'layout', description: 'Unmerge all merged areas overlapping a range.', mutatesStructure: true, required: ['sheet', 'range'], optional: [] },
  { name: 'setFrozenPanes', category: 'layout', description: 'Freeze top rows and/or left columns, or clear frozen panes.', mutatesStructure: false, required: ['sheet'], optional: ['rows', 'columns', 'clear'] },
  { name: 'setAutoFilter', category: 'layout', description: 'Set or clear a sheet AutoFilter range.', mutatesStructure: false, required: ['sheet'], optional: ['range', 'clear'] },
  { name: 'sortRange', category: 'layout', description: 'Sort rows or columns of a range by one or more sort conditions.', mutatesStructure: true, required: ['sheet', 'sort'], optional: [] },
  { name: 'setSheetTabColor', category: 'layout', description: 'Set or clear the #RRGGBB tab color of a sheet.', mutatesStructure: false, required: ['sheet', 'color'], optional: [] },
  { name: 'addTable', category: 'tables', description: 'Create an Excel table (list object) over a range on a sheet.', mutatesStructure: true, required: ['sheet', 'table'], optional: [] },
  { name: 'renameTable', category: 'tables', description: 'Rename an existing table and update all structured references.', mutatesStructure: true, required: ['table', 'name'], optional: [] },
  { name: 'deleteTable', category: 'tables', description: 'Delete a table and its cells.', mutatesStructure: true, required: ['table'], optional: [] },
  { name: 'convertTable', category: 'tables', description: 'Convert a table to a plain cell range and rewrite structured references.', mutatesStructure: true, required: ['table'], optional: [] },
  { name: 'defineName', category: 'names', description: 'Define or update a workbook-level or sheet-scoped defined name while preserving keep carriers.', mutatesStructure: false, required: ['name', 'ref'], optional: ['scope', 'hidden'] },
  { name: 'deleteName', category: 'names', description: 'Delete a user-defined name while preserving keep carriers.', mutatesStructure: false, required: ['name'], optional: ['scope'] },
  { name: 'setValidations', category: 'rules', description: 'Replace data validation rules on a sheet.', mutatesStructure: false, required: ['sheet', 'validations'], optional: [] },
  { name: 'setConditionalFormats', category: 'rules', description: 'Replace conditional formatting rules on a sheet.', mutatesStructure: false, required: ['sheet', 'conditionalFormats'], optional: [] },
]

const OPERATION_NAMES = new Set<string>(OPERATION_SPECS.map((s) => s.name))

/** Returns fresh copies of all supported operation descriptors. */
export function getWorkbookOperationsImpl(): WorkbookOperationSpec[] {
  return OPERATION_SPECS.map((spec) => ({
    ...spec,
    required: [...spec.required],
    optional: [...spec.optional],
  }))
}

const SCHEMA_DEFS: Record<string, Record<string, unknown>> = {
  ScalarValue: {
    oneOf: [
      { type: 'number' },
      { type: 'string' },
      { type: 'boolean' },
      { type: 'null' },
      { type: 'object', required: ['date'], additionalProperties: false, properties: { date: { type: 'string' } } },
    ],
  },
  NumberFormat: {
    oneOf: [{ type: 'string' }, { type: 'integer', minimum: 0, maximum: 49 }],
  },
  Color: {
    type: 'string',
    pattern: '^#[0-9A-Fa-f]{6}$',
  },
  StylePatch: {
    type: 'object',
    additionalProperties: false,
    properties: {
      font: {
        oneOf: [
          {
            type: 'object',
            additionalProperties: false,
            properties: {
              name: { type: ['string', 'null'] },
              size: { type: ['number', 'null'], minimum: 1, maximum: 409 },
              bold: { type: ['boolean', 'null'] },
              italic: { type: ['boolean', 'null'] },
              underline: { oneOf: [{ enum: ['single', 'double'] }, { type: 'null' }] },
              strike: { type: ['boolean', 'null'] },
              color: { oneOf: [{ $ref: '#/$defs/Color' }, { type: 'null' }] },
            },
          },
          { type: 'null' },
        ],
      },
      fill: {
        oneOf: [
          {
            type: 'object',
            required: ['color'],
            additionalProperties: false,
            properties: {
              color: { $ref: '#/$defs/Color' },
              pattern: { type: 'string' },
              patternColor: { $ref: '#/$defs/Color' },
            },
          },
          { type: 'null' },
        ],
      },
      border: {
        oneOf: [
          {
            type: 'object',
            additionalProperties: false,
            properties: {
              top: { type: ['object', 'null'] },
              right: { type: ['object', 'null'] },
              bottom: { type: ['object', 'null'] },
              left: { type: ['object', 'null'] },
            },
          },
          { type: 'null' },
        ],
      },
      alignment: {
        oneOf: [
          {
            type: 'object',
            additionalProperties: false,
            properties: {
              horizontal: { oneOf: [{ enum: ['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'] }, { type: 'null' }] },
              vertical: { oneOf: [{ enum: ['top', 'center', 'bottom', 'justify', 'distributed'] }, { type: 'null' }] },
              wrap: { type: ['boolean', 'null'] },
              indent: { type: ['integer', 'null'], minimum: 0, maximum: 250 },
              rotation: { oneOf: [{ type: 'integer', minimum: -90, maximum: 90 }, { const: 'vertical' }, { type: 'null' }] },
            },
          },
          { type: 'null' },
        ],
      },
      protection: {
        oneOf: [
          {
            type: 'object',
            additionalProperties: false,
            properties: {
              locked: { type: ['boolean', 'null'] },
              hidden: { type: ['boolean', 'null'] },
            },
          },
          { type: 'null' },
        ],
      },
    },
  },
  CellStyleInput: {
    oneOf: [{ type: 'integer', minimum: 0 }, { $ref: '#/$defs/StylePatch' }, { type: 'null' }],
  },
  CellNote: {
    type: 'object',
    required: ['text'],
    additionalProperties: false,
    properties: {
      text: { type: 'string' },
      author: { type: 'string' },
      shown: { type: 'boolean' },
    },
  },
  CellLink: {
    type: 'object',
    additionalProperties: false,
    anyOf: [{ required: ['url'] }, { required: ['location'] }],
    properties: {
      url: { type: 'string', minLength: 1 },
      location: { type: 'string', minLength: 1 },
      tooltip: { type: 'string' },
    },
  },
  CellRef: {
    type: 'object',
    required: ['sheet', 'cell'],
    additionalProperties: false,
    properties: {
      sheet: { type: 'string', minLength: 1 },
      cell: { type: 'string', minLength: 1 },
    },
  },
  RangeRef: {
    type: 'object',
    required: ['sheet', 'range'],
    additionalProperties: false,
    properties: {
      sheet: { type: 'string', minLength: 1 },
      range: { type: 'string', minLength: 1 },
    },
  },
  CellPatchItem: {
    type: 'object',
    required: ['sheet', 'cell'],
    additionalProperties: false,
    properties: {
      sheet: { type: 'string', minLength: 1 },
      cell: { type: 'string', minLength: 1 },
      value: { $ref: '#/$defs/ScalarValue' },
      formula: { type: ['string', 'null'] },
      numberFormat: { oneOf: [{ $ref: '#/$defs/NumberFormat' }, { type: 'null' }] },
      style: { $ref: '#/$defs/CellStyleInput' },
      note: { oneOf: [{ $ref: '#/$defs/CellNote' }, { type: 'null' }] },
      link: { oneOf: [{ $ref: '#/$defs/CellLink' }, { type: 'null' }] },
    },
  },
  MatrixCell: {
    oneOf: [
      { $ref: '#/$defs/ScalarValue' },
      {
        type: 'object',
        additionalProperties: false,
        properties: {
          value: { $ref: '#/$defs/ScalarValue' },
          formula: { type: ['string', 'null'] },
          numberFormat: { oneOf: [{ $ref: '#/$defs/NumberFormat' }, { type: 'null' }] },
          style: { $ref: '#/$defs/CellStyleInput' },
          note: { oneOf: [{ $ref: '#/$defs/CellNote' }, { type: 'null' }] },
          link: { oneOf: [{ $ref: '#/$defs/CellLink' }, { type: 'null' }] },
        },
      },
    ],
  },
}

const OP_SCHEMAS: Record<WorkbookPatchOpName, Record<string, unknown>> = {
  setCell: {
    type: 'object',
    required: ['op', 'sheet', 'cell'],
    additionalProperties: false,
    properties: {
      op: { const: 'setCell' },
      sheet: { type: 'string', minLength: 1 },
      cell: { type: 'string', minLength: 1 },
      value: { $ref: '#/$defs/ScalarValue' },
      formula: { type: ['string', 'null'] },
      numberFormat: { oneOf: [{ $ref: '#/$defs/NumberFormat' }, { type: 'null' }] },
      style: { $ref: '#/$defs/CellStyleInput' },
      note: { oneOf: [{ $ref: '#/$defs/CellNote' }, { type: 'null' }] },
      link: { oneOf: [{ $ref: '#/$defs/CellLink' }, { type: 'null' }] },
    },
  },
  setCells: {
    type: 'object',
    required: ['op', 'edits'],
    additionalProperties: false,
    properties: {
      op: { const: 'setCells' },
      edits: { type: 'array', items: { $ref: '#/$defs/CellPatchItem' } },
    },
  },
  setRange: {
    type: 'object',
    required: ['op', 'sheet', 'cell', 'values'],
    additionalProperties: false,
    properties: {
      op: { const: 'setRange' },
      sheet: { type: 'string', minLength: 1 },
      cell: { type: 'string', minLength: 1 },
      values: { type: 'array', items: { type: 'array', items: { $ref: '#/$defs/MatrixCell' } } },
      interpretFormulas: { type: 'boolean' },
    },
  },
  clearRange: {
    type: 'object',
    required: ['op', 'sheet', 'range'],
    additionalProperties: false,
    properties: {
      op: { const: 'clearRange' },
      sheet: { type: 'string', minLength: 1 },
      range: { type: 'string', minLength: 1 },
      what: { enum: ['contents', 'formats', 'all'] },
    },
  },
  formatRange: {
    type: 'object',
    required: ['op', 'sheet', 'range'],
    additionalProperties: false,
    properties: {
      op: { const: 'formatRange' },
      sheet: { type: 'string', minLength: 1 },
      range: { type: 'string', minLength: 1 },
      style: { $ref: '#/$defs/CellStyleInput' },
      numberFormat: { oneOf: [{ $ref: '#/$defs/NumberFormat' }, { type: 'null' }] },
      note: { oneOf: [{ $ref: '#/$defs/CellNote' }, { type: 'null' }] },
      link: { oneOf: [{ $ref: '#/$defs/CellLink' }, { type: 'null' }] },
    },
  },
  copyRange: {
    type: 'object',
    required: ['op', 'from', 'to'],
    additionalProperties: false,
    properties: {
      op: { const: 'copyRange' },
      from: { $ref: '#/$defs/RangeRef' },
      to: { $ref: '#/$defs/RangeRef' },
      paste: { enum: ['all', 'values', 'formulas', 'formats', 'validation', 'valuesAndNumberFormats', 'formulasAndNumberFormats', 'columnWidths', 'allExceptBorders', 'notes', 'allMergingConditionalFormats'] },
      transpose: { type: 'boolean' },
      skipBlanks: { type: 'boolean' },
    },
  },
  moveRange: {
    type: 'object',
    required: ['op', 'from', 'to'],
    additionalProperties: false,
    properties: {
      op: { const: 'moveRange' },
      from: { $ref: '#/$defs/RangeRef' },
      to: { $ref: '#/$defs/CellRef' },
    },
  },
  fillRange: {
    type: 'object',
    required: ['op', 'sheet', 'range', 'to'],
    additionalProperties: false,
    properties: {
      op: { const: 'fillRange' },
      sheet: { type: 'string', minLength: 1 },
      range: { type: 'string', minLength: 1 },
      to: { type: 'string', minLength: 1 },
      type: { enum: ['default', 'series', 'copy'] },
    },
  },
  replaceText: {
    type: 'object',
    required: ['op', 'sheet', 'query', 'replacement'],
    additionalProperties: false,
    properties: {
      op: { const: 'replaceText' },
      sheet: { type: 'string', minLength: 1 },
      range: { type: 'string', minLength: 1 },
      query: { type: 'string', minLength: 1 },
      replacement: { type: 'string' },
      caseSensitive: { type: 'boolean' },
      wholeCell: { type: 'boolean' },
      wildcards: { type: 'boolean' },
    },
  },
  addSheet: {
    type: 'object',
    required: ['op', 'name'],
    additionalProperties: false,
    properties: {
      op: { const: 'addSheet' },
      name: { type: 'string', minLength: 1 },
      before: { type: 'string', minLength: 1 },
    },
  },
  renameSheet: {
    type: 'object',
    required: ['op', 'sheet', 'name'],
    additionalProperties: false,
    properties: {
      op: { const: 'renameSheet' },
      sheet: { type: 'string', minLength: 1 },
      name: { type: 'string', minLength: 1 },
    },
  },
  deleteSheet: {
    type: 'object',
    required: ['op', 'sheet'],
    additionalProperties: false,
    properties: {
      op: { const: 'deleteSheet' },
      sheet: { type: 'string', minLength: 1 },
    },
  },
  copySheet: {
    type: 'object',
    required: ['op', 'sheet', 'name'],
    additionalProperties: false,
    properties: {
      op: { const: 'copySheet' },
      sheet: { type: 'string', minLength: 1 },
      name: { type: 'string', minLength: 1 },
      before: { type: 'string', minLength: 1 },
    },
  },
  moveSheet: {
    type: 'object',
    required: ['op', 'sheet'],
    additionalProperties: false,
    properties: {
      op: { const: 'moveSheet' },
      sheet: { type: 'string', minLength: 1 },
      before: { type: 'string', minLength: 1 },
    },
  },
  hideSheet: {
    type: 'object',
    required: ['op', 'sheet'],
    additionalProperties: false,
    properties: {
      op: { const: 'hideSheet' },
      sheet: { type: 'string', minLength: 1 },
      very: { type: 'boolean' },
    },
  },
  unhideSheet: {
    type: 'object',
    required: ['op', 'sheet'],
    additionalProperties: false,
    properties: {
      op: { const: 'unhideSheet' },
      sheet: { type: 'string', minLength: 1 },
    },
  },
  insertRows: {
    type: 'object',
    required: ['op', 'sheet', 'row'],
    additionalProperties: false,
    properties: {
      op: { const: 'insertRows' },
      sheet: { type: 'string', minLength: 1 },
      row: { type: 'integer', minimum: 1 },
      count: { type: 'integer', minimum: 1 },
    },
  },
  deleteRows: {
    type: 'object',
    required: ['op', 'sheet', 'row'],
    additionalProperties: false,
    properties: {
      op: { const: 'deleteRows' },
      sheet: { type: 'string', minLength: 1 },
      row: { type: 'integer', minimum: 1 },
      count: { type: 'integer', minimum: 1 },
    },
  },
  insertColumns: {
    type: 'object',
    required: ['op', 'sheet', 'column'],
    additionalProperties: false,
    properties: {
      op: { const: 'insertColumns' },
      sheet: { type: 'string', minLength: 1 },
      column: { type: 'string', minLength: 1 },
      count: { type: 'integer', minimum: 1 },
    },
  },
  deleteColumns: {
    type: 'object',
    required: ['op', 'sheet', 'column'],
    additionalProperties: false,
    properties: {
      op: { const: 'deleteColumns' },
      sheet: { type: 'string', minLength: 1 },
      column: { type: 'string', minLength: 1 },
      count: { type: 'integer', minimum: 1 },
    },
  },
  setColumns: {
    type: 'object',
    required: ['op', 'sheet', 'columns'],
    additionalProperties: false,
    properties: {
      op: { const: 'setColumns' },
      sheet: { type: 'string', minLength: 1 },
      columns: { type: 'string', minLength: 1 },
      width: { type: ['number', 'null'], minimum: 0, maximum: 255 },
      hidden: { type: ['boolean', 'null'] },
      style: { type: ['integer', 'null'], minimum: 0 },
      numberFormat: { oneOf: [{ $ref: '#/$defs/NumberFormat' }, { type: 'null' }] },
      fit: { type: 'boolean' },
    },
  },
  setRows: {
    type: 'object',
    required: ['op', 'sheet', 'rows'],
    additionalProperties: false,
    properties: {
      op: { const: 'setRows' },
      sheet: { type: 'string', minLength: 1 },
      rows: { type: 'string', minLength: 1 },
      height: { type: ['number', 'null'], minimum: 0, maximum: 409.5 },
      hidden: { type: ['boolean', 'null'] },
      style: { type: ['integer', 'null'], minimum: 0 },
      numberFormat: { oneOf: [{ $ref: '#/$defs/NumberFormat' }, { type: 'null' }] },
      fit: { type: 'boolean' },
    },
  },
  mergeCells: {
    type: 'object',
    required: ['op', 'sheet', 'range'],
    additionalProperties: false,
    properties: {
      op: { const: 'mergeCells' },
      sheet: { type: 'string', minLength: 1 },
      range: { type: 'string', minLength: 1 },
      across: { type: 'boolean' },
      center: { type: 'boolean' },
    },
  },
  unmergeCells: {
    type: 'object',
    required: ['op', 'sheet', 'range'],
    additionalProperties: false,
    properties: {
      op: { const: 'unmergeCells' },
      sheet: { type: 'string', minLength: 1 },
      range: { type: 'string', minLength: 1 },
    },
  },
  setFrozenPanes: {
    type: 'object',
    required: ['op', 'sheet'],
    additionalProperties: false,
    properties: {
      op: { const: 'setFrozenPanes' },
      sheet: { type: 'string', minLength: 1 },
      rows: { type: 'integer', minimum: 1, maximum: MAX_ROWS - 1 },
      columns: { type: 'integer', minimum: 1, maximum: MAX_COLS - 1 },
      clear: { type: 'boolean' },
    },
  },
  setAutoFilter: {
    type: 'object',
    required: ['op', 'sheet'],
    additionalProperties: false,
    properties: {
      op: { const: 'setAutoFilter' },
      sheet: { type: 'string', minLength: 1 },
      range: { type: 'string', minLength: 1 },
      clear: { type: 'boolean' },
    },
  },
  sortRange: {
    type: 'object',
    required: ['op', 'sheet', 'sort'],
    additionalProperties: false,
    properties: {
      op: { const: 'sortRange' },
      sheet: { type: 'string', minLength: 1 },
      sort: {
        type: 'object',
        required: ['range'],
        properties: {
          range: { type: 'string', minLength: 1 },
          caseSensitive: { type: 'boolean' },
          byColumns: { type: 'boolean' },
          conditions: { type: 'array', items: { type: 'object' } },
        },
      },
    },
  },
  setSheetTabColor: {
    type: 'object',
    required: ['op', 'sheet', 'color'],
    additionalProperties: false,
    properties: {
      op: { const: 'setSheetTabColor' },
      sheet: { type: 'string', minLength: 1 },
      color: { oneOf: [{ $ref: '#/$defs/Color' }, { type: 'null' }] },
    },
  },
  addTable: {
    type: 'object',
    required: ['op', 'sheet', 'table'],
    additionalProperties: false,
    properties: {
      op: { const: 'addTable' },
      sheet: { type: 'string', minLength: 1 },
      table: {
        type: 'object',
        required: ['name', 'range', 'columns'],
        properties: {
          name: { type: 'string', minLength: 1 },
          range: { type: 'string', minLength: 1 },
          headers: { type: 'boolean' },
          totals: { type: 'boolean' },
          columns: { type: 'array', items: { type: 'object', required: ['name'], properties: { name: { type: 'string' }, formula: { type: 'string' } } } },
        },
      },
    },
  },
  renameTable: {
    type: 'object',
    required: ['op', 'table', 'name'],
    additionalProperties: false,
    properties: {
      op: { const: 'renameTable' },
      table: { type: 'string', minLength: 1 },
      name: { type: 'string', minLength: 1 },
    },
  },
  deleteTable: {
    type: 'object',
    required: ['op', 'table'],
    additionalProperties: false,
    properties: {
      op: { const: 'deleteTable' },
      table: { type: 'string', minLength: 1 },
    },
  },
  convertTable: {
    type: 'object',
    required: ['op', 'table'],
    additionalProperties: false,
    properties: {
      op: { const: 'convertTable' },
      table: { type: 'string', minLength: 1 },
    },
  },
  defineName: {
    type: 'object',
    required: ['op', 'name', 'ref'],
    additionalProperties: false,
    properties: {
      op: { const: 'defineName' },
      name: { type: 'string', minLength: 1 },
      ref: { type: 'string', minLength: 1 },
      scope: { type: 'string', minLength: 1 },
      hidden: { type: 'boolean' },
    },
  },
  deleteName: {
    type: 'object',
    required: ['op', 'name'],
    additionalProperties: false,
    properties: {
      op: { const: 'deleteName' },
      name: { type: 'string', minLength: 1 },
      scope: { type: 'string', minLength: 1 },
    },
  },
  setValidations: {
    type: 'object',
    required: ['op', 'sheet', 'validations'],
    additionalProperties: false,
    properties: {
      op: { const: 'setValidations' },
      sheet: { type: 'string', minLength: 1 },
      validations: { type: 'array', items: { type: 'object' } },
    },
  },
  setConditionalFormats: {
    type: 'object',
    required: ['op', 'sheet', 'conditionalFormats'],
    additionalProperties: false,
    properties: {
      op: { const: 'setConditionalFormats' },
      sheet: { type: 'string', minLength: 1 },
      conditionalFormats: { type: 'array', items: { type: 'object' } },
    },
  },
}

/** Deep-clones plain JSON-compatible structures without relying on DOM/Node globals. */
function cloneJson<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T
}

/** Builds a Draft 2020-12 JSON Schema for all operations or a filtered `names` subset. */
export function getWorkbookPatchSchemaImpl(options?: WorkbookPatchSchemaOptions): WorkbookPatchSchema {
  let selected: WorkbookPatchOpName[] = OPERATION_SPECS.map((s) => s.name)
  if (options !== undefined) {
    const o = object(options, 'options', 'options such as { names: ["setCell"] }')
    onlyOptions(o, 'options', ['names'])
    if (o.names !== undefined) {
      const list = array(o.names, 'options.names', 'an array of operation names')
      const seen = new Set<WorkbookPatchOpName>()
      selected = []
      for (let i = 0; i < list.length; i++) {
        const name = checkString(list[i], `options.names[${i}]`)
        if (!OPERATION_NAMES.has(name)) {
          throw new InputError(`options.names[${i}]`, `unknown operation ${JSON.stringify(name)} (expected one of ${OPERATION_SPECS.map((s) => s.name).join(', ')})`)
        }
        const opName = name as WorkbookPatchOpName
        if (!seen.has(opName)) {
          seen.add(opName)
          selected.push(opName)
        }
      }
    }
  }
  return {
    $schema: 'https://json-schema.org/draft/2020-12/schema',
    title: 'WorkbookPatchOperations',
    description: 'Ordered list of atomic workbook patch operations for xlcalc/agent.',
    type: 'array',
    items: {
      oneOf: selected.map((name) => cloneJson(OP_SCHEMAS[name])),
    },
    $defs: cloneJson(SCHEMA_DEFS),
  }
}

const CARRIER_PREFIX_KEY = caseKey(CARRIER_PREFIX)

/** Checks whether a defined name string uses the reserved internal `xlsx/keep` carrier prefix (case-insensitive). */
export function hasCarrierPrefix(name: string): boolean {
  return caseKey(name).startsWith(CARRIER_PREFIX_KEY)
}

/** Checks whether a defined name is an internal workbook-scoped `xlsx/keep` carrier name. */
export function isCarrierName(n: NameInput): boolean {
  return !!n.hidden && n.scope === undefined && hasCarrierPrefix(n.name)
}

/** Validates and normalizes a cell patch item. */
function checkCellPatchItem(raw: unknown, path: string): WorkbookCellPatchInput {
  const o = object(raw, path, 'a cell patch object')
  onlyKeys(o, path, ['sheet', 'cell', 'value', 'formula', 'numberFormat', 'style', 'note', 'link'])
  checkString(o.sheet, `${path}.sheet`)
  checkString(o.cell, `${path}.cell`)
  if (o.formula !== undefined && o.formula !== null) checkString(o.formula, `${path}.formula`)
  return o as unknown as WorkbookCellPatchInput
}

/** Splits a cell patch into content (`setCells`) and formatting (`patchCells`) updates so StylePatch objects work everywhere. */
function splitCellUpdate(item: WorkbookCellPatchInput): { edit?: CellEdit; patch?: CellPatch } {
  const fields: CellFields = {}
  let hasContent = false
  if ('value' in item && item.value !== undefined) {
    fields.value = item.value
    if (item.value === null && item.formula === undefined) fields.formula = null
    hasContent = true
  }
  if ('formula' in item && item.formula !== undefined) {
    fields.formula = item.formula
    hasContent = true
  }

  const set: PatchFields = {}
  let hasPatch = false
  if ('style' in item && item.style !== undefined) {
    set.style = item.style
    hasPatch = true
  }
  if ('numberFormat' in item && item.numberFormat !== undefined) {
    set.numberFormat = item.numberFormat
    hasPatch = true
  }
  if ('note' in item && item.note !== undefined) {
    set.note = item.note
    hasPatch = true
  }
  if ('link' in item && item.link !== undefined) {
    set.link = item.link
    hasPatch = true
  }

  return {
    ...(hasContent ? { edit: { sheet: item.sheet, cell: item.cell, input: fields } } : {}),
    ...(hasPatch ? { patch: { sheet: item.sheet, cell: item.cell, set } } : {}),
  }
}

/** Converts a matrix entry into a `WorkbookCellPatchInput`. */
export function matrixCellToPatch(
  sheet: string,
  cell: string,
  entry: unknown,
  interpretFormulas: boolean,
  path: string,
): WorkbookCellPatchInput {
  if (entry === null || typeof entry === 'number' || typeof entry === 'boolean') {
    return { sheet, cell, value: entry }
  }
  if (typeof entry === 'string') {
    if (interpretFormulas && entry.startsWith('=')) return { sheet, cell, formula: entry }
    return { sheet, cell, value: entry }
  }
  if (isObject(entry)) {
    if ('date' in entry && Object.keys(entry).length === 1) {
      checkString(entry.date, `${path}.date`)
      return { sheet, cell, value: { date: entry.date as string } }
    }
    onlyKeys(entry, path, ['value', 'formula', 'numberFormat', 'style', 'note', 'link'])
    return {
      sheet,
      cell,
      ...(entry as Omit<WorkbookCellPatchInput, 'sheet' | 'cell'>),
    }
  }
  throw new InputError(path, `expected a scalar, { date }, or cell object, got ${what(entry)}`)
}

/** Sheet rename/delete event recorded during batch execution to keep visual metadata in sync. */
export type SheetVisualEvent =
  | { kind: 'rename'; from: string; to: string }
  | { kind: 'delete'; sheet: string }

/** Summary of side effects collected during batch execution. */
export interface ExecutionTrace {
  operationsApplied: number
  layoutChanged: string[]
  structureChanges: AddressMove[]
  sheetEvents: SheetVisualEvent[]
}

/** Finds a sheet in the current session book by case-insensitive name, or throws `AgentError('SHEET_NOT_FOUND')`. */
function requireSheet(session: Session, name: string, opIndex: number, opName: string) {
  const key = caseKey(name)
  const found = session.getBook().sheets.find((s) => caseKey(s.name) === key)
  if (!found) {
    throw new AgentError('SHEET_NOT_FOUND', `Sheet ${JSON.stringify(name)} not found`, { operationIndex: opIndex, operation: opName })
  }
  return found
}

/** Executes an array of patch operations against `session` in order. */
export function executeWorkbookOperations(session: Session, rawOperations: unknown): ExecutionTrace {
  const ops = array(rawOperations, 'operations', 'an array of workbook patch operations')
  const layoutChanged = new Set<string>()
  const structureChanges: AddressMove[] = []
  const sheetEvents: SheetVisualEvent[] = []

  const recordResult = (res: { layout?: string[]; moved?: AddressMove[] }) => {
    if (res.layout) for (const s of res.layout) layoutChanged.add(s)
    if (res.moved) structureChanges.push(...res.moved)
  }

  const runStructure = (opIndex: number, opName: string, structOp: Parameters<Session['editStructure']>[0]) => {
    const res = session.editStructure(structOp)
    if (!res.ok) {
      throw new AgentError('OPERATION_FAILED', `Operation ${opIndex} (${opName}) refused: ${res.message}`, {
        operationIndex: opIndex,
        operation: opName,
        refusalCode: res.code,
      })
    }
    recordResult(res)
  }

  for (let i = 0; i < ops.length; i++) {
    const path = `operations[${i}]`
    const raw = object(ops[i], path, 'a workbook patch operation')
    const opName = checkString(raw.op, `${path}.op`)
    if (!OPERATION_NAMES.has(opName)) {
      throw new InputError(`${path}.op`, `unknown operation ${JSON.stringify(opName)}`)
    }
    const op = raw as unknown as WorkbookPatchOp

    switch (op.op) {
      case 'setCell': {
        onlyKeys(raw, path, ['op', 'sheet', 'cell', 'value', 'formula', 'numberFormat', 'style', 'note', 'link'])
        const { op: _op, ...rest } = raw
        const item = checkCellPatchItem(rest, path)
        requireSheet(session, item.sheet, i, opName)
        if (!parseCell(item.cell)) {
          throw new InputError(`${path}.cell`, `expected an A1 cell address, got ${JSON.stringify(item.cell)}`)
        }
        const { edit, patch } = splitCellUpdate(item)
        if (edit) recordResult(session.setCells([edit]))
        if (patch) recordResult(session.patchCells([patch]))
        break
      }

      case 'setCells': {
        onlyKeys(raw, path, ['op', 'edits'])
        const list = array(raw.edits, `${path}.edits`, 'an array of cell edits')
        const edits: CellEdit[] = []
        const patches: CellPatch[] = []
        for (let j = 0; j < list.length; j++) {
          const item = checkCellPatchItem(list[j], `${path}.edits[${j}]`)
          requireSheet(session, item.sheet, i, opName)
          if (!parseCell(item.cell)) {
            throw new InputError(`${path}.edits[${j}].cell`, `expected an A1 cell address, got ${JSON.stringify(item.cell)}`)
          }
          const split = splitCellUpdate(item)
          if (split.edit) edits.push(split.edit)
          if (split.patch) patches.push(split.patch)
        }
        if (edits.length) recordResult(session.setCells(edits))
        if (patches.length) recordResult(session.patchCells(patches))
        break
      }

      case 'setRange': {
        onlyKeys(raw, path, ['op', 'sheet', 'cell', 'values', 'interpretFormulas'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const startText = checkString(raw.cell, `${path}.cell`)
        const start = parseCell(startText)
        if (!start) throw new InputError(`${path}.cell`, `expected an A1 cell address, got ${JSON.stringify(startText)}`)
        const rows = array(raw.values, `${path}.values`, 'a 2D array of cell values')
        const interpretFormulas = raw.interpretFormulas === undefined ? false : (checkBoolean(raw.interpretFormulas, `${path}.interpretFormulas`), raw.interpretFormulas as boolean)
        const edits: CellEdit[] = []
        const patches: CellPatch[] = []
        for (let r = 0; r < rows.length; r++) {
          const row = array(rows[r], `${path}.values[${r}]`, 'an array of cell values')
          for (let c = 0; c < row.length; c++) {
            const addr = cellAddress(start.row + r, start.col + c)
            const item = matrixCellToPatch(sheet, addr, row[c], interpretFormulas, `${path}.values[${r}][${c}]`)
            const split = splitCellUpdate(item)
            if (split.edit) edits.push(split.edit)
            if (split.patch) patches.push(split.patch)
          }
        }
        if (edits.length) recordResult(session.setCells(edits))
        if (patches.length) recordResult(session.patchCells(patches))
        break
      }

      case 'clearRange': {
        onlyKeys(raw, path, ['op', 'sheet', 'range', 'what'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const range = checkString(raw.range, `${path}.range`)
        const whatKind = raw.what === undefined ? 'contents' : (checkOneOf(raw.what, `${path}.what`, ['contents', 'formats', 'all']), raw.what as ClearKind)
        recordResult(session.clearCells([{ sheet, range }], whatKind))
        break
      }

      case 'formatRange': {
        onlyKeys(raw, path, ['op', 'sheet', 'range', 'style', 'numberFormat', 'note', 'link'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const range = checkString(raw.range, `${path}.range`)
        const set: PatchFields = {}
        if (raw.style !== undefined) set.style = raw.style as PatchFields['style']
        if (raw.numberFormat !== undefined) set.numberFormat = raw.numberFormat as PatchFields['numberFormat']
        if (raw.note !== undefined) set.note = raw.note as PatchFields['note']
        if (raw.link !== undefined) set.link = raw.link as PatchFields['link']
        recordResult(session.patchCells([{ sheet, range, set }]))
        break
      }

      case 'copyRange': {
        onlyKeys(raw, path, ['op', 'from', 'to', 'paste', 'transpose', 'skipBlanks'])
        const from = object(raw.from, `${path}.from`, 'a { sheet, range } object')
        onlyKeys(from, `${path}.from`, ['sheet', 'range'])
        const to = object(raw.to, `${path}.to`, 'a { sheet, range } object')
        onlyKeys(to, `${path}.to`, ['sheet', 'range'])
        if (raw.transpose !== undefined) checkBoolean(raw.transpose, `${path}.transpose`)
        if (raw.skipBlanks !== undefined) checkBoolean(raw.skipBlanks, `${path}.skipBlanks`)
        const fromSheet = checkString(from.sheet, `${path}.from.sheet`)
        const toSheet = checkString(to.sheet, `${path}.to.sheet`)
        requireSheet(session, fromSheet, i, opName)
        requireSheet(session, toSheet, i, opName)
        runStructure(i, opName, {
          op: 'copyRange',
          from: { sheet: fromSheet, range: checkString(from.range, `${path}.from.range`) },
          to: { sheet: toSheet, range: checkString(to.range, `${path}.to.range`) },
          ...(raw.paste !== undefined ? { paste: raw.paste as PasteKind } : {}),
          ...(raw.transpose !== undefined ? { transpose: raw.transpose as boolean } : {}),
          ...(raw.skipBlanks !== undefined ? { skipBlanks: raw.skipBlanks as boolean } : {}),
        })
        break
      }

      case 'moveRange': {
        onlyKeys(raw, path, ['op', 'from', 'to'])
        const from = object(raw.from, `${path}.from`, 'a { sheet, range } object')
        onlyKeys(from, `${path}.from`, ['sheet', 'range'])
        const to = object(raw.to, `${path}.to`, 'a { sheet, cell } object')
        onlyKeys(to, `${path}.to`, ['sheet', 'cell'])
        const fromSheet = checkString(from.sheet, `${path}.from.sheet`)
        const toSheet = checkString(to.sheet, `${path}.to.sheet`)
        requireSheet(session, fromSheet, i, opName)
        requireSheet(session, toSheet, i, opName)
        runStructure(i, opName, {
          op: 'moveRange',
          from: { sheet: fromSheet, range: checkString(from.range, `${path}.from.range`) },
          to: { sheet: toSheet, cell: checkString(to.cell, `${path}.to.cell`) },
        })
        break
      }

      case 'fillRange': {
        onlyKeys(raw, path, ['op', 'sheet', 'range', 'to', 'type'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const range = checkString(raw.range, `${path}.range`)
        const to = checkString(raw.to, `${path}.to`)
        if (raw.type !== undefined) checkOneOf(raw.type, `${path}.type`, ['default', 'series', 'copy'])
        runStructure(i, opName, {
          op: 'fillRange',
          sheet,
          range,
          to,
          ...(raw.type !== undefined ? { type: raw.type as FillType } : {}),
        })
        break
      }

      case 'replaceText': {
        onlyKeys(raw, path, ['op', 'sheet', 'range', 'query', 'replacement', 'caseSensitive', 'wholeCell', 'wildcards'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const query = checkString(raw.query, `${path}.query`)
        const replacement = checkString(raw.replacement, `${path}.replacement`)
        let targetRange: string
        if (raw.range !== undefined) {
          targetRange = checkString(raw.range, `${path}.range`)
        } else {
          const extent = session.getUsedRange(sheet)
          if (extent.rows === 0 || extent.columns === 0) break
          targetRange = rangeAddress({ top: 1, left: 1, bottom: extent.rows, right: extent.columns })
        }
        if (raw.caseSensitive !== undefined) checkBoolean(raw.caseSensitive, `${path}.caseSensitive`)
        if (raw.wholeCell !== undefined) checkBoolean(raw.wholeCell, `${path}.wholeCell`)
        if (raw.wildcards !== undefined) checkBoolean(raw.wildcards, `${path}.wildcards`)
        recordResult(
          session.replaceInCells([{ sheet, range: targetRange }], query, replacement, {
            ...(raw.caseSensitive !== undefined ? { caseSensitive: raw.caseSensitive as boolean } : {}),
            ...(raw.wholeCell !== undefined ? { wholeCell: raw.wholeCell as boolean } : {}),
            ...(raw.wildcards !== undefined ? { wildcards: raw.wildcards as boolean } : {}),
          }),
        )
        break
      }

      case 'addSheet': {
        onlyKeys(raw, path, ['op', 'name', 'before'])
        const name = checkString(raw.name, `${path}.name`)
        const before = raw.before === undefined ? undefined : checkString(raw.before, `${path}.before`)
        if (before !== undefined) requireSheet(session, before, i, opName)
        runStructure(i, opName, { op: 'insertSheet', name, ...(before !== undefined ? { before } : {}) })
        break
      }

      case 'renameSheet': {
        onlyKeys(raw, path, ['op', 'sheet', 'name'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const name = checkString(raw.name, `${path}.name`)
        runStructure(i, opName, { op: 'renameSheet', sheet, name })
        sheetEvents.push({ kind: 'rename', from: sheet, to: name })
        break
      }

      case 'deleteSheet': {
        onlyKeys(raw, path, ['op', 'sheet'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        runStructure(i, opName, { op: 'deleteSheet', sheet })
        sheetEvents.push({ kind: 'delete', sheet })
        break
      }

      case 'copySheet': {
        onlyKeys(raw, path, ['op', 'sheet', 'name', 'before'])
        const srcName = checkString(raw.sheet, `${path}.sheet`)
        const dstName = checkString(raw.name, `${path}.name`)
        const before = raw.before === undefined ? undefined : checkString(raw.before, `${path}.before`)
        const srcSheet = requireSheet(session, srcName, i, opName)
        if (before !== undefined) requireSheet(session, before, i, opName)
        // replaceCells discards held values when it installs a formula. Refuse before inserting a broken copy.
        for (const [address, cell] of Object.entries(srcSheet.cells)) {
          if (cell.held !== undefined) {
            throw new AgentError('OPERATION_FAILED', `Cannot copy held value at ${srcName}!${address}`, {
              operationIndex: i, operation: opName, refusalCode: 'held_value',
            })
          }
        }
        const bookBefore = session.getBook()
        const srcSheetIdx = bookBefore.sheets.findIndex((s) => caseKey(s.name) === caseKey(srcSheet.name))
        const srcCopy = cloneJson(srcSheet)

        // Allocate unique workbook-wide table names before inserting the sheet or rewriting formulas.
        const tableRenames = new Map<string, string>()
        const clonedTables: TableInput[] = []
        if (srcCopy.tables && srcCopy.tables.length > 0) {
          const taken = new Set<string>()
          for (const n of bookBefore.names ?? []) taken.add(caseKey(n.name))
          for (const s of bookBefore.sheets) {
            for (const t of s.tables ?? []) taken.add(caseKey(t.name))
          }
          for (const t of srcCopy.tables) {
            let suffix = 2
            let candidate = `${t.name}_${suffix}`
            while (taken.has(caseKey(candidate))) {
              suffix++
              candidate = `${t.name}_${suffix}`
            }
            if (candidate.length > 255) {
              const tail = `_${suffix}`
              candidate = `${t.name.slice(0, 255 - tail.length)}${tail}`
              while (taken.has(caseKey(candidate))) {
                suffix++
                const nextTail = `_${suffix}`
                candidate = `${t.name.slice(0, 255 - nextTail.length)}${nextTail}`
              }
            }
            taken.add(caseKey(candidate))
            tableRenames.set(caseKey(t.name), candidate)
            clonedTables.push({ ...t, name: candidate })
          }
        }
        const tablesModel = tableRenames.size > 0 ? tablesOf(bookBefore) : undefined
        const rewriteCopiedTables = (formula: string, at: { s: number; r: number } | null, enclosing?: Table): string => {
          if (!tablesModel || tableRenames.size === 0) return formula
          return rewriteTableRefs(formula, tablesModel, enclosing, at, (t) => {
            const renamed = tableRenames.get(caseKey(t.name))
            return renamed ? { table: renamed } : undefined
          })
        }

        runStructure(i, opName, { op: 'insertSheet', name: dstName, ...(before !== undefined ? { before } : {}) })

        // Apply looks, then columns and rows layout before cells so row/column styles and hidden rows stay intact.
        if (srcCopy.looks && srcCopy.looks.length > 0) {
          const lookPatches: CellPatch[] = []
          for (const look of srcCopy.looks) {
            const set: PatchFields = {}
            if (look.style !== undefined) set.style = look.style
            if (look.numberFormat !== undefined) set.numberFormat = look.numberFormat
            if (Object.keys(set).length > 0) {
              lookPatches.push({ sheet: dstName, range: look.range, set })
            }
          }
          if (lookPatches.length > 0) recordResult(session.patchCells(lookPatches))
        }

        const earlyLayout: LayoutEdit[] = []
        if (srcCopy.columns) {
          for (const [span, col] of Object.entries(srcCopy.columns)) {
            earlyLayout.push({ sheet: dstName, columns: span, set: col as LinePatch<ColumnInput> })
          }
        }
        if (srcCopy.rows) {
          for (const [span, row] of Object.entries(srcCopy.rows)) {
            earlyLayout.push({ sheet: dstName, rows: span, set: row as LinePatch<RowInput> })
          }
        }
        if (earlyLayout.length) recordResult(session.setLayout(earlyLayout))

        const cellReplaces: CellReplace[] = []
        for (const [addr, cell] of Object.entries(srcCopy.cells)) {
          const cellCopy = cell
          if (cellCopy.formula !== undefined && tablesModel) {
            const pos = parseCell(addr)
            const r = pos ? pos.row - 1 : 0
            const c = pos ? pos.col - 1 : 0
            const enclosing = tableAt(tablesModel, srcSheetIdx, r, c)
            cellCopy.formula = rewriteCopiedTables(cellCopy.formula, { s: srcSheetIdx, r }, enclosing)
          }
          if (Object.keys(cellCopy).length > 0) {
            cellReplaces.push({ sheet: dstName, cell: addr, input: cellCopy as CellInput })
          }
        }
        if (cellReplaces.length) recordResult(session.replaceCells(cellReplaces))

        for (const t of clonedTables) {
          const tableCopy: TableInput = {
            ...t,
            columns: t.columns.map((col) =>
              col.formula !== undefined
                ? { ...col, formula: rewriteCopiedTables(col.formula, { s: srcSheetIdx, r: 0 }) }
                : col,
            ),
          }
          runStructure(i, opName, { op: 'addTable', sheet: dstName, table: tableCopy })
        }

        const lateLayout: LayoutEdit[] = []
        if (srcCopy.merges && srcCopy.merges.length > 0) lateLayout.push({ sheet: dstName, merges: srcCopy.merges })
        if (srcCopy.autoFilter) lateLayout.push({ sheet: dstName, autoFilter: srcCopy.autoFilter })
        if (srcCopy.filtered) lateLayout.push({ sheet: dstName, filtered: true })
        if (srcCopy.sort) lateLayout.push({ sheet: dstName, sort: srcCopy.sort })
        if (srcCopy.frozen) lateLayout.push({ sheet: dstName, frozen: srcCopy.frozen })
        if (srcCopy.tabColor) lateLayout.push({ sheet: dstName, tabColor: srcCopy.tabColor })
        if (srcCopy.outline) lateLayout.push({ sheet: dstName, outline: srcCopy.outline })
        if (srcCopy.print) lateLayout.push({ sheet: dstName, print: srcCopy.print })
        if (srcCopy.protection) lateLayout.push({ sheet: dstName, protection: srcCopy.protection })
        if (srcCopy.validations && srcCopy.validations.length > 0) lateLayout.push({ sheet: dstName, validations: srcCopy.validations })
        if (srcCopy.conditionalFormats && srcCopy.conditionalFormats.length > 0) lateLayout.push({ sheet: dstName, conditionalFormats: srcCopy.conditionalFormats })
        if (lateLayout.length) recordResult(session.setLayout(lateLayout))

        // Copy sheet-scoped defined names (excluding internal keep carriers) to the new sheet.
        const srcKey = caseKey(srcCopy.name)
        const scopedNames = (bookBefore.names ?? []).filter(
          (n) => !isCarrierName(n) && n.scope !== undefined && caseKey(n.scope) === srcKey,
        )
        if (scopedNames.length > 0) {
          const currentBook = session.getBook()
          const currentSheets = sheetNames(currentBook)
          const renameMap = new Map([[srcKey, dstName]])
          const copiedNames: NameInput[] = scopedNames.map((n) => {
            let ref = rewriteFormula(n.ref, null, null, renaming(renameMap), currentSheets)
            ref = rewriteCopiedTables(ref, null)
            return {
              name: n.name,
              ref,
              scope: dstName,
              ...(n.hidden ? { hidden: true } : {}),
            }
          })
          recordResult(session.setNames([...(currentBook.names ?? []), ...copiedNames]))
        }

        if (srcCopy.hidden) {
          runStructure(i, opName, {
            op: 'hideSheet',
            sheet: dstName,
            ...(srcCopy.hidden === 'very' ? { very: true } : {}),
          })
        }
        break
      }

      case 'moveSheet': {
        onlyKeys(raw, path, ['op', 'sheet', 'before'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const before = raw.before === undefined ? undefined : checkString(raw.before, `${path}.before`)
        if (before !== undefined) requireSheet(session, before, i, opName)
        runStructure(i, opName, { op: 'moveSheet', sheet, ...(before !== undefined ? { before } : {}) })
        break
      }

      case 'hideSheet': {
        onlyKeys(raw, path, ['op', 'sheet', 'very'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        if (raw.very !== undefined) checkBoolean(raw.very, `${path}.very`)
        runStructure(i, opName, { op: 'hideSheet', sheet, ...(raw.very !== undefined ? { very: raw.very as boolean } : {}) })
        break
      }

      case 'unhideSheet': {
        onlyKeys(raw, path, ['op', 'sheet'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        runStructure(i, opName, { op: 'unhideSheet', sheet })
        break
      }

      case 'insertRows': {
        onlyKeys(raw, path, ['op', 'sheet', 'row', 'count'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        checkNumber(raw.row, `${path}.row`, 1, Number.MAX_SAFE_INTEGER, true)
        if (raw.count !== undefined) checkNumber(raw.count, `${path}.count`, 1, Number.MAX_SAFE_INTEGER, true)
        runStructure(i, opName, { op: 'insertRows', sheet, row: raw.row as number, ...(raw.count !== undefined ? { count: raw.count as number } : {}) })
        break
      }

      case 'deleteRows': {
        onlyKeys(raw, path, ['op', 'sheet', 'row', 'count'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        checkNumber(raw.row, `${path}.row`, 1, Number.MAX_SAFE_INTEGER, true)
        if (raw.count !== undefined) checkNumber(raw.count, `${path}.count`, 1, Number.MAX_SAFE_INTEGER, true)
        runStructure(i, opName, { op: 'deleteRows', sheet, row: raw.row as number, ...(raw.count !== undefined ? { count: raw.count as number } : {}) })
        break
      }

      case 'insertColumns': {
        onlyKeys(raw, path, ['op', 'sheet', 'column', 'count'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const column = checkString(raw.column, `${path}.column`)
        if (raw.count !== undefined) checkNumber(raw.count, `${path}.count`, 1, Number.MAX_SAFE_INTEGER, true)
        runStructure(i, opName, { op: 'insertColumns', sheet, column, ...(raw.count !== undefined ? { count: raw.count as number } : {}) })
        break
      }

      case 'deleteColumns': {
        onlyKeys(raw, path, ['op', 'sheet', 'column', 'count'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const column = checkString(raw.column, `${path}.column`)
        if (raw.count !== undefined) checkNumber(raw.count, `${path}.count`, 1, Number.MAX_SAFE_INTEGER, true)
        runStructure(i, opName, { op: 'deleteColumns', sheet, column, ...(raw.count !== undefined ? { count: raw.count as number } : {}) })
        break
      }

      case 'setColumns': {
        onlyKeys(raw, path, ['op', 'sheet', 'columns', 'width', 'hidden', 'style', 'numberFormat', 'fit'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const columns = checkString(raw.columns, `${path}.columns`)
        if (raw.fit !== undefined) checkBoolean(raw.fit, `${path}.fit`)
        if (raw.fit === true) {
          if (raw.width !== undefined) {
            throw new InputError(`${path}.width`, 'cannot combine width with fit: true')
          }
          const set: LinePatch<ColumnInput> = {}
          if (raw.hidden !== undefined) set.hidden = raw.hidden as boolean | null
          if (raw.style !== undefined) set.style = raw.style as number | null
          if (raw.numberFormat !== undefined) set.numberFormat = raw.numberFormat as NumberFormat | null
          if (Object.keys(set).length > 0) recordResult(session.setLayout([{ sheet, columns, set }]))
          recordResult(session.setLayout([{ sheet, columns, fit: true }]))
        } else {
          const set: LinePatch<ColumnInput> = {}
          if (raw.width !== undefined) set.width = raw.width as number | null
          if (raw.hidden !== undefined) set.hidden = raw.hidden as boolean | null
          if (raw.style !== undefined) set.style = raw.style as number | null
          if (raw.numberFormat !== undefined) set.numberFormat = raw.numberFormat as NumberFormat | null
          recordResult(session.setLayout([{ sheet, columns, set }]))
        }
        break
      }

      case 'setRows': {
        onlyKeys(raw, path, ['op', 'sheet', 'rows', 'height', 'hidden', 'style', 'numberFormat', 'fit'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const rows = checkString(raw.rows, `${path}.rows`)
        if (raw.fit !== undefined) checkBoolean(raw.fit, `${path}.fit`)
        if (raw.fit === true) {
          if (raw.height !== undefined) {
            throw new InputError(`${path}.height`, 'cannot combine height with fit: true')
          }
          const set: LinePatch<RowInput> = {}
          if (raw.hidden !== undefined) set.hidden = raw.hidden as boolean | null
          if (raw.style !== undefined) set.style = raw.style as number | null
          if (raw.numberFormat !== undefined) set.numberFormat = raw.numberFormat as NumberFormat | null
          if (Object.keys(set).length > 0) recordResult(session.setLayout([{ sheet, rows, set }]))
          recordResult(session.setLayout([{ sheet, rows, fit: true }]))
        } else {
          const set: LinePatch<RowInput> = {}
          if (raw.height !== undefined) set.height = raw.height as number | null
          if (raw.hidden !== undefined) set.hidden = raw.hidden as boolean | null
          if (raw.style !== undefined) set.style = raw.style as number | null
          if (raw.numberFormat !== undefined) set.numberFormat = raw.numberFormat as NumberFormat | null
          recordResult(session.setLayout([{ sheet, rows, set }]))
        }
        break
      }

      case 'mergeCells': {
        onlyKeys(raw, path, ['op', 'sheet', 'range', 'across', 'center'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const range = checkString(raw.range, `${path}.range`)
        if (raw.across !== undefined) checkBoolean(raw.across, `${path}.across`)
        if (raw.center !== undefined) checkBoolean(raw.center, `${path}.center`)
        runStructure(i, opName, {
          op: 'mergeCells',
          sheet,
          range,
          ...(raw.across !== undefined ? { across: raw.across as boolean } : {}),
          ...(raw.center !== undefined ? { center: raw.center as boolean } : {}),
        })
        break
      }

      case 'unmergeCells': {
        onlyKeys(raw, path, ['op', 'sheet', 'range'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const range = checkString(raw.range, `${path}.range`)
        runStructure(i, opName, { op: 'unmergeCells', sheet, range })
        break
      }

      case 'setFrozenPanes': {
        onlyKeys(raw, path, ['op', 'sheet', 'rows', 'columns', 'clear'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        if (raw.clear !== undefined) checkBoolean(raw.clear, `${path}.clear`)
        if (raw.rows !== undefined) checkNumber(raw.rows, `${path}.rows`, 1, MAX_ROWS - 1, true)
        if (raw.columns !== undefined) checkNumber(raw.columns, `${path}.columns`, 1, MAX_COLS - 1, true)
        if (raw.clear) {
          recordResult(session.setLayout([{ sheet, frozen: null }]))
        } else {
          const frozen: { rows?: number; columns?: number } = {}
          if (raw.rows !== undefined) frozen.rows = raw.rows as number
          if (raw.columns !== undefined) frozen.columns = raw.columns as number
          recordResult(session.setLayout([{ sheet, frozen }]))
        }
        break
      }

      case 'setAutoFilter': {
        onlyKeys(raw, path, ['op', 'sheet', 'range', 'clear'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        if (raw.clear !== undefined) checkBoolean(raw.clear, `${path}.clear`)
        if (raw.range !== undefined) {
          const rangeText = checkString(raw.range, `${path}.range`)
          if (!parseRange(rangeText)) throw new InputError(`${path}.range`, `expected an A1 range, got ${JSON.stringify(rangeText)}`)
        }
        if (raw.clear) {
          recordResult(session.setLayout([{ sheet, autoFilter: null, showRows: true }]))
        } else {
          const range = checkString(raw.range, `${path}.range`)
          recordResult(session.setLayout([{ sheet, autoFilter: { range } }]))
        }
        break
      }

      case 'sortRange': {
        onlyKeys(raw, path, ['op', 'sheet', 'sort'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const sort = object(raw.sort, `${path}.sort`, 'a FilterSort object') as unknown as FilterSort
        runStructure(i, opName, { op: 'sortRange', sheet, sort })
        break
      }

      case 'setSheetTabColor': {
        onlyKeys(raw, path, ['op', 'sheet', 'color'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        if (raw.color !== null) checkString(raw.color, `${path}.color`)
        recordResult(session.setLayout([{ sheet, tabColor: raw.color as Color | null }]))
        break
      }

      case 'addTable': {
        onlyKeys(raw, path, ['op', 'sheet', 'table'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const table = object(raw.table, `${path}.table`, 'a TableInput object') as unknown as TableInput
        runStructure(i, opName, { op: 'addTable', sheet, table })
        break
      }

      case 'renameTable': {
        onlyKeys(raw, path, ['op', 'table', 'name'])
        const table = checkString(raw.table, `${path}.table`)
        const name = checkString(raw.name, `${path}.name`)
        runStructure(i, opName, { op: 'renameTable', table, name })
        break
      }

      case 'deleteTable': {
        onlyKeys(raw, path, ['op', 'table'])
        const table = checkString(raw.table, `${path}.table`)
        runStructure(i, opName, { op: 'deleteTable', table })
        break
      }

      case 'convertTable': {
        onlyKeys(raw, path, ['op', 'table'])
        const table = checkString(raw.table, `${path}.table`)
        runStructure(i, opName, { op: 'convertTable', table })
        break
      }

      case 'defineName': {
        onlyKeys(raw, path, ['op', 'name', 'ref', 'scope', 'hidden'])
        const name = checkString(raw.name, `${path}.name`)
        const ref = checkString(raw.ref, `${path}.ref`)
        const scope = raw.scope === undefined ? undefined : checkString(raw.scope, `${path}.scope`)
        if (scope !== undefined) requireSheet(session, scope, i, opName)
        if (raw.hidden !== undefined) checkBoolean(raw.hidden, `${path}.hidden`)
        if (hasCarrierPrefix(name)) {
          throw new InputError(`${path}.name`, `reserved internal prefix ${JSON.stringify(CARRIER_PREFIX)}`)
        }
        const existing = session.getBook().names ?? []
        const key = caseKey(name)
        const scopeKey = scope === undefined ? '' : caseKey(scope)
        const next: NameInput[] = existing.filter(
          (n) => isCarrierName(n) || caseKey(n.name) !== key || (n.scope === undefined ? '' : caseKey(n.scope)) !== scopeKey,
        )
        next.push({
          name,
          ref,
          ...(scope !== undefined ? { scope } : {}),
          ...(raw.hidden !== undefined ? { hidden: raw.hidden as boolean } : {}),
        })
        recordResult(session.setNames(next))
        break
      }

      case 'deleteName': {
        onlyKeys(raw, path, ['op', 'name', 'scope'])
        const name = checkString(raw.name, `${path}.name`)
        const scope = raw.scope === undefined ? undefined : checkString(raw.scope, `${path}.scope`)
        if (scope !== undefined) requireSheet(session, scope, i, opName)
        if (scope === undefined && hasCarrierPrefix(name)) {
          throw new InputError(`${path}.name`, `reserved internal prefix ${JSON.stringify(CARRIER_PREFIX)}`)
        }
        const existing = session.getBook().names ?? []
        const key = caseKey(name)
        const scopeKey = scope === undefined ? '' : caseKey(scope)
        let removed = false
        const next: NameInput[] = []
        for (const n of existing) {
          if (!isCarrierName(n) && caseKey(n.name) === key && (n.scope === undefined ? '' : caseKey(n.scope)) === scopeKey) {
            removed = true
            continue
          }
          next.push(n)
        }
        if (!removed) {
          throw new AgentError('OPERATION_FAILED', `Defined name ${JSON.stringify(name)} not found`, {
            operationIndex: i,
            operation: opName,
          })
        }
        recordResult(session.setNames(next))
        break
      }

      case 'setValidations': {
        onlyKeys(raw, path, ['op', 'sheet', 'validations'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const validations = array(raw.validations, `${path}.validations`, 'an array of DataValidation rules') as DataValidation[]
        recordResult(session.setLayout([{ sheet, validations }]))
        break
      }

      case 'setConditionalFormats': {
        onlyKeys(raw, path, ['op', 'sheet', 'conditionalFormats'])
        const sheet = checkString(raw.sheet, `${path}.sheet`)
        requireSheet(session, sheet, i, opName)
        const conditionalFormats = array(raw.conditionalFormats, `${path}.conditionalFormats`, 'an array of ConditionalFormat rules') as ConditionalFormat[]
        recordResult(session.setLayout([{ sheet, conditionalFormats }]))
        break
      }
    }
  }

  return {
    operationsApplied: ops.length,
    layoutChanged: [...layoutChanged],
    structureChanges,
    sheetEvents,
  }
}
