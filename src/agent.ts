/**
 * The `./agent` subpath: high-level workbook inspection, range reads, creation, dry-run preview,
 * atomic editing over kept `.xlsx` packages, post-edit verification, and stateful undo/redo sessions.
 * Built on `xlcalc/xlsx/keep`, `xlcalc/xlsx`, and `xlcalc/xlsx/crypto` with pure-TypeScript SHA-256
 * optimistic concurrency checks (`base`) and zero `node:*` imports. Each call refuses options it does not take.
 */
import { strict } from './strict-args.js'
import {
  createWorkbookImpl,
  editWorkbookImpl,
  inspectWorkbookImpl,
  openWorkbookSessionImpl,
  previewWorkbookEditImpl,
  readWorkbookRangeImpl,
  verifyWorkbookEditImpl,
  type CreateWorkbookOptions,
  type CreateWorkbookSheetInput,
  type EditWorkbookOptions,
  type InspectWorkbookOptions,
  type OpenWorkbookSessionOptions,
  type PreviewWorkbookEditOptions,
  type SearchWorkbookQuery,
  type WorkbookSearchResult,
  type ReadWorkbookRangeOptions,
  type VerifyWorkbookEditOptions,
  type WorkbookCachedMismatch,
  type WorkbookCellDiff,
  type WorkbookCellError,
  type WorkbookCellValueType,
  type WorkbookCreated,
  type WorkbookDefinedNameSummary,
  type WorkbookEditPreview,
  type WorkbookEditResult,
  type WorkbookEditVerification,
  type WorkbookEncryptionOptions,
  type WorkbookInspection,
  type WorkbookRangeCell,
  type WorkbookRangeRead,
  type WorkbookReadCommonOptions,
  type WorkbookSession,
  type WorkbookSessionApplyOptions,
  type WorkbookSessionApplyResult,
  type WorkbookSessionInspectOptions,
  type WorkbookSessionReadRangeOptions,
  type WorkbookSessionSaveOptions,
  type WorkbookSessionSaveResult,
  type WorkbookSessionUndoResult,
  type WorkbookSheetSummary,
  type WorkbookVerificationFinding,
} from './agent-core.js'
import {
  AgentError,
  getWorkbookOperationsImpl,
  getWorkbookPatchSchemaImpl,
  type AgentErrorCode,
  type WorkbookCellPatchInput,
  type WorkbookMatrixCell,
  type WorkbookOperationCategory,
  type WorkbookOperationSpec,
  type WorkbookPatchOp,
  type WorkbookPatchOpName,
  type WorkbookPatchSchema,
  type WorkbookPatchSchemaOptions,
} from './agent-ops.js'

export { AgentError }
export type {
  AgentErrorCode,
  CreateWorkbookOptions,
  CreateWorkbookSheetInput,
  EditWorkbookOptions,
  InspectWorkbookOptions,
  OpenWorkbookSessionOptions,
  PreviewWorkbookEditOptions,
  SearchWorkbookQuery,
  WorkbookSearchResult,
  ReadWorkbookRangeOptions,
  VerifyWorkbookEditOptions,
  WorkbookCachedMismatch,
  WorkbookCellDiff,
  WorkbookCellError,
  WorkbookCellPatchInput,
  WorkbookCellValueType,
  WorkbookCreated,
  WorkbookDefinedNameSummary,
  WorkbookEditPreview,
  WorkbookEditResult,
  WorkbookEditVerification,
  WorkbookEncryptionOptions,
  WorkbookInspection,
  WorkbookMatrixCell,
  WorkbookOperationCategory,
  WorkbookOperationSpec,
  WorkbookPatchOp,
  WorkbookPatchOpName,
  WorkbookPatchSchema,
  WorkbookPatchSchemaOptions,
  WorkbookRangeCell,
  WorkbookRangeRead,
  WorkbookReadCommonOptions,
  WorkbookSession,
  WorkbookSessionApplyOptions,
  WorkbookSessionApplyResult,
  WorkbookSessionInspectOptions,
  WorkbookSessionReadRangeOptions,
  WorkbookSessionSaveOptions,
  WorkbookSessionSaveResult,
  WorkbookSessionUndoResult,
  WorkbookSheetSummary,
  WorkbookVerificationFinding,
}

/** Returns descriptors for all patch operations supported by `xlcalc/agent`. */
export const getWorkbookOperations = /* @__PURE__ */ strict(function getWorkbookOperations(): WorkbookOperationSpec[] {
  return getWorkbookOperationsImpl()
})

/** Returns a Draft 2020-12 JSON Schema for workbook patch operation arrays, optionally filtered by `options.names`. */
export const getWorkbookPatchSchema = /* @__PURE__ */ strict(function getWorkbookPatchSchema(
  options?: WorkbookPatchSchemaOptions,
): WorkbookPatchSchema {
  return getWorkbookPatchSchemaImpl(options)
})

/** Inspects a workbook's sheets, used ranges, tables, PivotTables, charts, defined names, formula errors, and input SHA-256 `base`. */
export const inspectWorkbook = /* @__PURE__ */ strict(async function inspectWorkbook(
  input: Uint8Array | ArrayBuffer,
  options?: InspectWorkbookOptions,
): Promise<WorkbookInspection> {
  return inspectWorkbookImpl(input, options)
})

/** Reads a bounded A1 range (or the sheet's used range) with calculated values, formulas, types, and resolved formatting. */
export const readWorkbookRange = /* @__PURE__ */ strict(async function readWorkbookRange(
  input: Uint8Array | ArrayBuffer,
  options?: ReadWorkbookRangeOptions,
): Promise<WorkbookRangeRead> {
  return readWorkbookRangeImpl(input, options)
})

/** Searches the workbook with Excel wildcard, case, and range filters. */
export const searchWorkbook = /* @__PURE__ */ strict(async function searchWorkbook(
  input: Uint8Array | ArrayBuffer,
  query: SearchWorkbookQuery,
  options?: OpenWorkbookSessionOptions,
): Promise<WorkbookSearchResult> {
  const session = await openWorkbookSessionImpl(input, options)
  try {
    return session.search(query)
  } finally {
    session.close()
  }
})

/** Creates a new valid `.xlsx` workbook from scratch with formula recalculation, cached values, optional encryption, and SHA-256 `base`. */
export const createWorkbook = /* @__PURE__ */ strict(async function createWorkbook(
  options?: CreateWorkbookOptions,
): Promise<WorkbookCreated> {
  return createWorkbookImpl(options)
})

/** Simulates workbook patch operations without modifying the input bytes, checking `base`, recalculating formulas, and reporting diffs and errors. */
export const previewWorkbookEdit = /* @__PURE__ */ strict(async function previewWorkbookEdit(
  input: Uint8Array | ArrayBuffer,
  operations: WorkbookPatchOp[],
  options?: PreviewWorkbookEditOptions,
): Promise<WorkbookEditPreview> {
  return previewWorkbookEditImpl(input, operations, options)
})

/** Atomically applies patch operations over a kept `.xlsx` package with optimistic `base` SHA-256 verification, recalculation, and optional password changes. */
export const editWorkbook = /* @__PURE__ */ strict(async function editWorkbook(
  input: Uint8Array | ArrayBuffer,
  operations: WorkbookPatchOp[],
  options?: EditWorkbookOptions,
): Promise<WorkbookEditResult> {
  return editWorkbookImpl(input, operations, options)
})

/** Verifies an edited workbook against the original by reopening both, recalculating formulas, checking cached formula values, and detecting new errors. */
export const verifyWorkbookEdit = /* @__PURE__ */ strict(async function verifyWorkbookEdit(
  before: Uint8Array | ArrayBuffer,
  after: Uint8Array | ArrayBuffer,
  options?: VerifyWorkbookEditOptions,
): Promise<WorkbookEditVerification> {
  return verifyWorkbookEditImpl(before, after, options)
})

/** Opens a stateful kept workbook session supporting inspect, range reads, dry-run preview, atomic apply with rollback, undo/redo, and save. */
export const openWorkbookSession = /* @__PURE__ */ strict(async function openWorkbookSession(
  input: Uint8Array | ArrayBuffer,
  options?: OpenWorkbookSessionOptions,
): Promise<WorkbookSession> {
  return openWorkbookSessionImpl(input, options)
})
