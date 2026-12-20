/**
 * End-to-end tests for `xlcalc/agent`: catalog & JSON Schema, workbook creation, inspection,
 * range reading, dry-run preview, atomic kept editing, optimistic SHA-256 `base` concurrency,
 * Agile password encryption lifecycle, post-edit verification, and stateful undo/redo sessions.
 */
import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { build } from 'esbuild'
import { describe, expect, it } from 'vitest'
import { compute, InputError, type BookInput } from '../src/index.js'
import { CryptoError, isEncryptedWorkbook } from '../src/xlsx-crypto.js'
import { openKept } from '../src/xlsx-keep.js'
import { readXlsx, writeXlsx } from '../src/xlsx.js'
import { libUrl } from './fixtures/target.js'
import {
  AgentError,
  createWorkbook,
  editWorkbook,
  getWorkbookOperations,
  getWorkbookPatchSchema,
  inspectWorkbook,
  openWorkbookSession,
  previewWorkbookEdit,
  readWorkbookRange,
  verifyWorkbookEdit,
} from '../src/agent.js'

const CLOCK = { now: '2026-10-04T12:00:00Z', seed: 7 } as const
const FAST_CRYPTO = { spinCount: 1000 } as const

function nodeSha256(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex')
}

describe('xlcalc/agent', () => {
  it('catalogs operations and builds full or filtered Draft 2020-12 JSON Schema', () => {
    const ops = getWorkbookOperations()
    expect(ops.length).toBeGreaterThanOrEqual(30)
    const names = ops.map((o) => o.name)
    expect(names).toEqual(expect.arrayContaining([
      'setCell', 'setCells', 'setRange', 'clearRange', 'formatRange',
      'addSheet', 'renameSheet', 'deleteSheet', 'copySheet',
      'insertRows', 'deleteRows', 'insertColumns', 'deleteColumns',
      'defineName', 'deleteName', 'addTable', 'mergeCells',
    ]))

    const full = getWorkbookPatchSchema()
    expect(full.$schema).toBe('https://json-schema.org/draft/2020-12/schema')
    expect(full.type).toBe('array')
    expect(full.items.oneOf.length).toBe(ops.length)

    const filtered = getWorkbookPatchSchema({ names: ['setCell', 'addSheet', 'setCell'] })
    expect(filtered.items.oneOf.length).toBe(2)
    expect(filtered.items.oneOf.map((s) => (s.properties as { op: { const: string } }).op.const)).toEqual(['setCell', 'addSheet'])

    // Returned schema is a defensive copy
    filtered.items.oneOf.pop()
    expect(getWorkbookPatchSchema({ names: ['setCell', 'addSheet'] }).items.oneOf.length).toBe(2)

    expect(() => getWorkbookPatchSchema({ names: ['notAnOp' as never] })).toThrow(InputError)
    expect(() => getWorkbookPatchSchema({ unknown: true } as never)).toThrow(InputError)
  })

  it('creates workbooks from scratch with formulas, cached values, deterministic SHA-256 base, and optional encryption', async () => {
    const empty = await createWorkbook()
    expect(empty.sheets).toEqual(['Sheet1'])
    expect(empty.encrypted).toBe(false)
    expect(empty.base).toBe(nodeSha256(empty.data))
    expect(empty.errors).toEqual([])

    const created = await createWorkbook({
      clock: CLOCK,
      sheets: [
        {
          name: 'Revenue',
          rows: [
            ['Product', 'Qty', 'Price', 'Total'],
            ['Widget', 4, 12.5, '=B2*C2'],
            ['Gadget', 3, 20, '=B3*C3'],
            ['Sum', null, null, '=SUM(D2:D3)'],
          ],
          interpretFormulas: true,
          frozen: { rows: 1 },
          tabColor: '#1E88E5',
        },
      ],
      names: [{ name: 'TaxRate', ref: '0.1' }],
      operations: [
        { op: 'setCell', sheet: 'Revenue', cell: 'E1', value: 'WithTax', style: { font: { bold: true } } },
        { op: 'setCell', sheet: 'Revenue', cell: 'E4', formula: 'D4*(1+TaxRate)', numberFormat: '#,##0.00' },
      ],
    })

    expect(created.base).toBe(nodeSha256(created.data))
    expect(created.errors).toEqual([])

    const inspected = await inspectWorkbook(created.data, { clock: CLOCK })
    expect(inspected.base).toBe(created.base)
    expect(inspected.encrypted).toBe(false)
    expect(inspected.sheetCount).toBe(1)
    expect(inspected.sheets[0].name).toBe('Revenue')
    expect(inspected.sheets[0].usedRange).toBe('A1:E4')
    expect(inspected.sheets[0].formulaCount).toBe(4)
    expect(inspected.sheets[0].errorCount).toBe(0)
    expect(inspected.sheets[0].frozen).toEqual({ rows: 1 })
    expect(inspected.names).toEqual([{ name: 'TaxRate', ref: '0.1' }])

    const range = await readWorkbookRange(created.data, { sheet: 'revenue', range: 'D2:E4', clock: CLOCK })
    expect(range.sheet).toBe('Revenue')
    expect(range.range).toBe('D2:E4')
    expect(range.rows).toEqual([
      [50, null],
      [60, null],
      [110, 121],
    ])
    const e4 = range.cells.find((c) => c.cell === 'E4')
    expect(e4).toMatchObject({
      cell: 'E4',
      value: 121,
      type: 'number',
      formula: 'D4*(1+TaxRate)',
      numberFormat: '#,##0.00',
    })

    // Encrypted creation
    const secret = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'S', cells: { A1: { value: 21 }, A2: { formula: 'A1*2' } } }],
      password: 'top-secret',
      encryption: FAST_CRYPTO,
    })
    expect(secret.encrypted).toBe(true)
    expect(isEncryptedWorkbook(secret.data)).toBe(true)
    expect(secret.base).toBe(nodeSha256(secret.data))

    await expect(inspectWorkbook(secret.data)).rejects.toMatchObject({ name: 'AgentError', code: 'PASSWORD_REQUIRED' })
    await expect(inspectWorkbook(secret.data, { password: 'wrong' })).rejects.toBeInstanceOf(CryptoError)

    const encInspect = await inspectWorkbook(secret.data, { password: 'top-secret', clock: CLOCK })
    expect(encInspect.encrypted).toBe(true)
    expect(encInspect.encryption?.scheme).toBe('agile')
    expect(encInspect.base).toBe(secret.base)
  })

  it('reads ranges with bounds limits, column/row selectors, includeEmpty, and cached-only mode', async () => {
    const wb = await createWorkbook({
      clock: CLOCK,
      sheets: [
        {
          name: 'Data',
          cells: {
            A1: { value: 'K' },
            B1: { value: 'V' },
            A2: { value: 'x' },
            B2: { formula: '10+5', note: { text: 'computed' } },
          },
        },
        { name: 'Empty' },
      ],
    })

    const colB = await readWorkbookRange(wb.data, { sheet: 0, range: 'B:B', clock: CLOCK })
    expect(colB.range).toBe('B1:B2')
    expect(colB.rows).toEqual([['V'], [15]])
    expect(colB.cells.find((c) => c.cell === 'B2')?.note).toEqual({ text: 'computed' })

    const row1 = await readWorkbookRange(wb.data, { sheet: 'Data', range: '1:1', includeMatrix: false, clock: CLOCK })
    expect(row1.range).toBe('A1:B1')
    expect(row1.rows).toBeUndefined()
    expect(row1.cells.map((c) => c.value)).toEqual(['K', 'V'])

    const withEmpty = await readWorkbookRange(wb.data, { sheet: 'Data', range: 'A1:C2', includeEmpty: true, clock: CLOCK })
    expect(withEmpty.cells.length).toBe(6)
    expect(withEmpty.cells.find((c) => c.cell === 'C1')).toMatchObject({ value: null, type: 'empty' })

    const emptySheet = await readWorkbookRange(wb.data, { sheet: 'Empty' })
    expect(emptySheet.range).toBeNull()
    expect(emptySheet.cells).toEqual([])
    expect(emptySheet.rows).toEqual([])

    const cachedOnly = await readWorkbookRange(wb.data, { sheet: 'Data', range: 'B2', recalculate: false })
    expect(cachedOnly.cells[0].value).toBe(15)

    await expect(readWorkbookRange(wb.data, { sheet: 'Data', range: 'A1:Z100', maxCells: 50 }))
      .rejects.toMatchObject({ name: 'AgentError', code: 'RANGE_TOO_LARGE' })

    await expect(readWorkbookRange(wb.data, { sheet: 'NoSuchSheet' }))
      .rejects.toMatchObject({ name: 'AgentError', code: 'SHEET_NOT_FOUND' })
  })

  it('previews and edits workbooks with recalculation, structural ops, keep-carrier preservation, and stale base rejection', async () => {
    const wb = await createWorkbook({
      clock: CLOCK,
      sheets: [
        {
          name: 'Model',
          rows: [
            ['Item', 'Amount'],
            ['Alpha', 100],
            ['Beta', 200],
            ['Total', '=SUM(B2:B3)'],
          ],
          interpretFormulas: true,
        },
      ],
    })
    const originalCopy = wb.data.slice()

    const ops = [
      { op: 'insertRows' as const, sheet: 'Model', row: 3, count: 1 },
      { op: 'setRange' as const, sheet: 'Model', cell: 'A3', values: [['Inserted', 50]] },
      { op: 'formatRange' as const, sheet: 'Model', range: 'B2:B5', numberFormat: '#,##0', style: { font: { bold: true } } },
      { op: 'defineName' as const, name: 'Multiplier', ref: '2' },
      { op: 'setCell' as const, sheet: 'Model', cell: 'C5', formula: 'B5*Multiplier' },
      { op: 'copySheet' as const, sheet: 'Model', name: 'ModelCopy' },
      { op: 'addSheet' as const, name: 'Notes' },
      { op: 'setCell' as const, sheet: 'Notes', cell: 'A1', value: 'Summary' },
      { op: 'renameSheet' as const, sheet: 'Notes', name: 'Summary' },
      { op: 'mergeCells' as const, sheet: 'Summary', range: 'A1:B1', center: true },
    ]

    const preview = await previewWorkbookEdit(wb.data, ops, { base: wb.base, clock: CLOCK })
    expect(preview.base).toBe(wb.base)
    expect(preview.operationsApplied).toBe(ops.length)
    expect(preview.sheetsAfter).toEqual(['Model', 'ModelCopy', 'Summary'])
    expect(preview.newErrors).toEqual([])
    expect(preview.structureChanges.length).toBeGreaterThan(0)
    // Input buffer was not mutated
    expect(wb.data).toEqual(originalCopy)

    // Stale base fails both preview and edit
    await expect(previewWorkbookEdit(wb.data, ops, { base: '0'.repeat(64) }))
      .rejects.toMatchObject({ name: 'AgentError', code: 'STALE_BASE' })
    await expect(editWorkbook(wb.data, ops, { base: '0'.repeat(64) }))
      .rejects.toMatchObject({ name: 'AgentError', code: 'STALE_BASE' })

    const edited = await editWorkbook(wb.data, ops, { base: wb.base, clock: CLOCK })
    expect(edited.beforeBase).toBe(wb.base)
    expect(edited.base).toBe(nodeSha256(edited.data))
    expect(edited.base).not.toBe(wb.base)
    expect(edited.newErrors).toEqual([])

    const readModel = await readWorkbookRange(edited.data, { sheet: 'Model', range: 'A1:C5', clock: CLOCK })
    expect(readModel.rows).toEqual([
      ['Item', 'Amount', null],
      ['Alpha', 100, null],
      ['Inserted', 50, null],
      ['Beta', 200, null],
      ['Total', 350, 700],
    ])
    expect(readModel.cells.find((c) => c.cell === 'B5')?.formula).toBe('SUM(B2:B4)')

    const readCopy = await readWorkbookRange(edited.data, { sheet: 'ModelCopy', range: 'B5:C5', clock: CLOCK })
    expect(readCopy.rows).toEqual([[350, 700]])

    const verification = await verifyWorkbookEdit(wb.data, edited.data, {
      clock: CLOCK,
      expectedBeforeBase: wb.base,
      expectedAfterBase: edited.base,
    })
    expect(verification.ok).toBe(true)
    expect(verification.baseChanged).toBe(true)
    expect(verification.addedSheets).toEqual(['ModelCopy', 'Summary'])
    expect(verification.cachedMismatches).toEqual([])
    expect(verification.newErrors).toEqual([])
    expect(verification.findings).toEqual([])
  })

  it('enforces atomicity on batch failure in editWorkbook and verifies error/cache detection', async () => {
    const wb = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'Only', cells: { A1: { value: 10 }, A2: { formula: 'A1*2' } } }],
    })
    const beforeCopy = wb.data.slice()

    // Second operation fails (cannot delete the last visible sheet)
    await expect(
      editWorkbook(wb.data, [
        { op: 'setCell', sheet: 'Only', cell: 'A1', value: 999 },
        { op: 'deleteSheet', sheet: 'Only' },
      ], { base: wb.base, clock: CLOCK }),
    ).rejects.toMatchObject({ name: 'AgentError', code: 'OPERATION_FAILED', operationIndex: 1, operation: 'deleteSheet', refusalCode: 'last_sheet' })

    expect(wb.data).toEqual(beforeCopy)

    // Introduce a #DIV/0! error and verify verifyWorkbookEdit flags it
    const broken = await editWorkbook(wb.data, [
      { op: 'setCell', sheet: 'Only', cell: 'A3', formula: 'A1/0' },
    ], { base: wb.base, clock: CLOCK })

    const checkStrict = await verifyWorkbookEdit(wb.data, broken.data, { clock: CLOCK })
    expect(checkStrict.ok).toBe(false)
    expect(checkStrict.newErrors).toHaveLength(1)
    expect(checkStrict.newErrors[0]).toMatchObject({ sheet: 'Only', cell: 'A3', error: 'DIV0' })
    expect(checkStrict.findings.some((f) => f.code === 'NEW_FORMULA_ERROR' && f.severity === 'error')).toBe(true)

    const checkLenient = await verifyWorkbookEdit(wb.data, broken.data, { clock: CLOCK, failOnNewErrors: false })
    expect(checkLenient.ok).toBe(true)

    // Verify stale/omitted cached values are caught
    const noCache = (await writeXlsx({
      book: { sheets: [{ name: 'Only', cells: { A1: { value: 10 }, A2: { formula: 'A1*2' } } }] },
    })).data
    const cacheCheck = await verifyWorkbookEdit(wb.data, noCache, { clock: CLOCK })
    expect(cacheCheck.ok).toBe(false)
    expect(cacheCheck.cachedMismatches).toHaveLength(1)
    expect(cacheCheck.findings.some((f) => f.code === 'CACHED_VALUE_MISMATCH')).toBe(true)
  })

  it('supports full password lifecycle (set, preserve, rotate, remove) across editWorkbook and verifyWorkbookEdit', async () => {
    const plain = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'Vault', cells: { A1: { value: 1 }, B1: { formula: 'A1+10' } } }],
    })

    // 1. Plain -> encrypted
    const step1 = await editWorkbook(plain.data, [{ op: 'setCell', sheet: 'Vault', cell: 'A1', value: 2 }], {
      base: plain.base,
      savePassword: 'pw1',
      encryption: FAST_CRYPTO,
      clock: CLOCK,
    })
    expect(step1.encrypted).toBe(true)
    expect(isEncryptedWorkbook(step1.data)).toBe(true)

    // 2. Encrypted -> preserved encryption when savePassword is omitted
    const step2 = await editWorkbook(step1.data, [{ op: 'setCell', sheet: 'Vault', cell: 'A1', value: 3 }], {
      base: step1.base,
      password: 'pw1',
      encryption: FAST_CRYPTO,
      clock: CLOCK,
    })
    expect(step2.encrypted).toBe(true)
    expect((await readWorkbookRange(step2.data, { sheet: 'Vault', range: 'B1', password: 'pw1', clock: CLOCK })).rows).toEqual([[13]])

    // 3. Rotate password pw1 -> pw2
    const step3 = await editWorkbook(step2.data, [{ op: 'setCell', sheet: 'Vault', cell: 'A1', value: 4 }], {
      base: step2.base,
      password: 'pw1',
      savePassword: 'pw2',
      encryption: FAST_CRYPTO,
      clock: CLOCK,
    })
    expect(step3.encrypted).toBe(true)
    await expect(inspectWorkbook(step3.data, { password: 'pw1' })).rejects.toBeInstanceOf(CryptoError)

    const verifyRotated = await verifyWorkbookEdit(step2.data, step3.data, {
      beforePassword: 'pw1',
      afterPassword: 'pw2',
      clock: CLOCK,
    })
    expect(verifyRotated.ok).toBe(true)
    expect(verifyRotated.beforeEncrypted).toBe(true)
    expect(verifyRotated.afterEncrypted).toBe(true)

    // 4. Remove password (savePassword: null)
    const step4 = await editWorkbook(step3.data, [{ op: 'setCell', sheet: 'Vault', cell: 'A1', value: 5 }], {
      base: step3.base,
      password: 'pw2',
      savePassword: null,
      clock: CLOCK,
    })
    expect(step4.encrypted).toBe(false)
    expect(isEncryptedWorkbook(step4.data)).toBe(false)
    expect((await readWorkbookRange(step4.data, { sheet: 'Vault', range: 'B1', clock: CLOCK })).rows).toEqual([[15]])
  })

  it('supports stateful sessions with atomic rollback on batch error, undo/redo, and kept saves', async () => {
    const initial = await createWorkbook({
      clock: CLOCK,
      sheets: [
        {
          name: 'Plan',
          cells: {
            A1: { value: 10 },
            A2: { value: 20 },
            A3: { formula: 'SUM(A1:A2)' },
          },
        },
      ],
    })

    const session = await openWorkbookSession(initial.data, { base: initial.base, clock: CLOCK })
    expect(session.base).toBe(initial.base)
    expect(session.revision).toBe(0)
    expect(session.dirty).toBe(false)
    expect(session.history).toEqual({ undo: 0, redo: 0 })

    // Preview does not mutate session
    const prev = session.preview([{ op: 'setCell', sheet: 'Plan', cell: 'A1', value: 50 }])
    expect(prev.changedCells.find((c) => c.cell === 'A3')?.afterValue).toBe(70)
    expect(session.revision).toBe(0)
    expect(session.readRange({ sheet: 'Plan', range: 'A3' }).rows).toEqual([[30]])

    // Apply batch 1
    const r1 = session.apply([
      { op: 'setCell', sheet: 'Plan', cell: 'A1', value: 100 },
      { op: 'addSheet', name: 'Extra' },
    ])
    expect(r1.revision).toBe(1)
    expect(session.dirty).toBe(true)
    expect(session.history).toEqual({ undo: 1, redo: 0 })
    expect(session.readRange({ sheet: 'Plan', range: 'A3' }).rows).toEqual([[120]])

    // Undo batch 1 (now redo stack has 1 entry, revision stays strictly monotonic)
    const undone = session.undo()
    expect(undone).not.toBeNull()
    expect(undone?.sheets).toEqual(['Plan'])
    expect(session.revision).toBe(2)
    expect(session.dirty).toBe(false)
    expect(session.history).toEqual({ undo: 0, redo: 1 })
    expect(session.readRange({ sheet: 'Plan', range: 'A3' }).rows).toEqual([[30]])

    // Failing batch MUST roll back completely AND preserve redo stack
    expect(() =>
      session.apply([
        { op: 'setCell', sheet: 'Plan', cell: 'A1', value: 999 },
        { op: 'deleteSheet', sheet: 'Plan' },
      ]),
    ).toThrow(AgentError)
    expect(session.revision).toBe(2)
    expect(session.history).toEqual({ undo: 0, redo: 1 })
    expect(session.readRange({ sheet: 'Plan', range: 'A1:A3' }).rows).toEqual([[10], [20], [30]])

    // Redo batch 1 still works after rolled-back batch!
    const redone = session.redo()
    expect(redone).not.toBeNull()
    expect(redone?.sheets).toEqual(['Plan', 'Extra'])
    expect(session.revision).toBe(3)
    expect(session.dirty).toBe(true)
    expect(session.readRange({ sheet: 'Plan', range: 'A3' }).rows).toEqual([[120]])

    // Save encrypted, then edit again and save preserving encryption
    const saved1 = await session.save({ savePassword: 'sess-pw', encryption: FAST_CRYPTO })
    expect(saved1.encrypted).toBe(true)
    expect(saved1.base).toBe(nodeSha256(saved1.data))
    expect(session.dirty).toBe(false)
    expect(session.base).toBe(saved1.base)

    session.apply([{ op: 'setCell', sheet: 'Extra', cell: 'A1', value: 'Hello' }])
    expect(session.dirty).toBe(true)
    const saved2 = await session.save({ encryption: FAST_CRYPTO })
    expect(saved2.encrypted).toBe(true)
    expect((await readWorkbookRange(saved2.data, { sheet: 'Extra', range: 'A1', password: 'sess-pw', clock: CLOCK })).rows).toEqual([['Hello']])

    // Strict args on session methods
    expect(() => (session.readRange as (...args: unknown[]) => unknown)({ sheet: 'Plan' }, { extra: true })).toThrow(InputError)

    // Close marks session closed and blocks subsequent calls
    session.close()
    expect(session.closed).toBe(true)
    expect(() => session.inspect()).toThrow(AgentError)
    await expect(session.save()).rejects.toMatchObject({ name: 'AgentError', code: 'SESSION_CLOSED' })
  })

  it('supports tables, sorting, autofilter, columns/rows, copy/move/fill/replace, sheet visibility, and defined name deletion', async () => {
    const wb = await createWorkbook({
      clock: CLOCK,
      sheets: [
        {
          name: 'Ops',
          rows: [
            ['Name', 'Score'],
            ['Charlie', 30],
            ['Alice', 10],
            ['Bob', 20],
          ],
        },
        { name: 'Aux', cells: { A1: { value: 'hello world' } } },
      ],
    })

    const res = await editWorkbook(wb.data, [
      { op: 'addTable', sheet: 'Ops', table: { name: 'Scores', range: 'A1:B4', columns: [{ name: 'Name' }, { name: 'Score' }] } },
      { op: 'renameTable', table: 'Scores', name: 'Results' },
      { op: 'convertTable', table: 'Results' },
      { op: 'sortRange', sheet: 'Ops', sort: { range: 'A2:B4', conditions: [{ range: 'B2:B4' }] } },
      { op: 'setAutoFilter', sheet: 'Ops', range: 'A1:B4' },
      { op: 'setColumns', sheet: 'Ops', columns: 'A:B', width: 18 },
      { op: 'setRows', sheet: 'Ops', rows: '1', height: 24 },
      { op: 'insertColumns', sheet: 'Ops', column: 'C', count: 1 },
      { op: 'setCell', sheet: 'Ops', cell: 'C1', value: 'Rank' },
      { op: 'setCell', sheet: 'Ops', cell: 'C2', value: 1 },
      { op: 'fillRange', sheet: 'Ops', range: 'C2', to: 'C2:C4', type: 'series' },
      { op: 'copyRange', from: { sheet: 'Ops', range: 'A1:C4' }, to: { sheet: 'Ops', range: 'E1:G4' }, paste: 'values' },
      { op: 'moveRange', from: { sheet: 'Ops', range: 'E1:G4' }, to: { sheet: 'Ops', cell: 'F1' } },
      { op: 'clearRange', sheet: 'Ops', range: 'F1:H4', what: 'all' },
      { op: 'replaceText', sheet: 'Aux', query: 'world', replacement: 'excel' },
      { op: 'hideSheet', sheet: 'Aux' },
      { op: 'unhideSheet', sheet: 'Aux' },
      { op: 'moveSheet', sheet: 'Aux', before: 'Ops' },
      { op: 'defineName', name: 'TempName', ref: 'Ops!$B$2:$B$4' },
      { op: 'deleteName', name: 'TempName' },
    ], { base: wb.base, clock: CLOCK })

    expect(res.sheetsAfter).toEqual(['Aux', 'Ops'])
    const opsData = await readWorkbookRange(res.data, { sheet: 'Ops', range: 'A1:C4', clock: CLOCK })
    expect(opsData.rows).toEqual([
      ['Name', 'Score', 'Rank'],
      ['Alice', 10, 1],
      ['Bob', 20, 2],
      ['Charlie', 30, 3],
    ])
    const auxData = await readWorkbookRange(res.data, { sheet: 'Aux', range: 'A1', clock: CLOCK })
    expect(auxData.rows).toEqual([['hello excel']])

    const verified = await verifyWorkbookEdit(wb.data, res.data, { clock: CLOCK })
    expect(verified.ok).toBe(true)
  })

  it('preserves existing kept workbook parts (print/xlsm) on edit and keeps agent isolated from base entries', async () => {
    const fixture = new Uint8Array(await readFile(new URL('./excel/print-formats/print.xlsm', import.meta.url)))
    const inspected = await inspectWorkbook(fixture, { clock: CLOCK })
    expect(inspected.base).toBe(nodeSha256(fixture))
    expect(inspected.sheetCount).toBeGreaterThan(0)

    const targetSheet = inspected.sheets[0].name
    const edited = await editWorkbook(fixture, [
      { op: 'setCell', sheet: targetSheet, cell: 'Z1', value: 'kept-edit' },
    ], { base: inspected.base, clock: CLOCK })
    const reread = await readWorkbookRange(edited.data, { sheet: targetSheet, range: 'Z1', clock: CLOCK })
    expect(reread.rows).toEqual([['kept-edit']])

    // Verify browser bundle of xlcalc/agent has 0 node:* imports and base entries load 0 agent modules
    const lib = (file: string) => JSON.stringify(fileURLToPath(libUrl(file)))
    const agentBundle = await build({
      stdin: { contents: `export * from ${lib('agent.js')}`, loader: 'ts', resolveDir: fileURLToPath(new URL('..', import.meta.url)) },
      bundle: true,
      minify: true,
      format: 'esm',
      platform: 'browser',
      target: 'es2020',
      preserveSymlinks: true,
      write: false,
      metafile: true,
      logLevel: 'silent',
    })
    const agentInputs = Object.keys(Object.values(agentBundle.metafile.outputs)[0].inputs)
    expect(agentInputs.filter((f) => f.startsWith('node:'))).toEqual([])
    expect(agentBundle.outputFiles[0].text).not.toMatch(/\b(?:from|require\s*\()\s*["']node:/)

    for (const entry of ['index.js', 'core.js', 'xlsx.js', 'xlsx-keep.js', 'xls.js', 'xls-connections.js', 'xlsb.js', 'xlsx-print.js', 'xlsx-charts.js', 'xlsx-drawingml.js', 'csv.js']) {
      const r = await build({
        stdin: { contents: `export * from ${lib(entry)}`, loader: 'ts', resolveDir: fileURLToPath(new URL('..', import.meta.url)) },
        bundle: true,
        minify: true,
        format: 'esm',
        platform: 'browser',
        target: 'es2020',
        preserveSymlinks: true,
        write: false,
        metafile: true,
        logLevel: 'silent',
      })
      const loaded = Object.keys(Object.values(r.metafile.outputs)[0].inputs)
      expect(loaded.filter((f) => /\/agent(?:-[\w-]+)?\.(?:ts|js)$/.test(f)), entry).toEqual([])
    }
  }, 60_000)

  it('reports CYCLE diagnostics across create, inspect, preview, edit, verify, and session (P0.1)', async () => {
    const cyclicCreated = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'Loop', cells: { A1: { formula: 'B1+1' }, B1: { formula: 'A1+1' } } }],
    })
    expect(cyclicCreated.errors.length).toBeGreaterThanOrEqual(2)
    expect(cyclicCreated.errors.every((e) => e.error === 'CYCLE' && typeof e.message === 'string' && e.message.length > 0)).toBe(true)

    const inspected = await inspectWorkbook(cyclicCreated.data, { clock: CLOCK })
    expect(inspected.totals.errors).toBeGreaterThanOrEqual(2)
    expect(inspected.sheets[0].errorCount).toBeGreaterThanOrEqual(2)
    expect(inspected.errors.some((e) => e.cell === 'A1' && e.error === 'CYCLE' && !!e.message)).toBe(true)

    const clean = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'S', cells: { A1: { value: 1 }, B1: { formula: 'A1+1' } } }],
    })
    const cycleOps = [{ op: 'setCell' as const, sheet: 'S', cell: 'A1', formula: 'B1+1' }]

    const preview = await previewWorkbookEdit(clean.data, cycleOps, { base: clean.base, clock: CLOCK })
    expect(preview.newErrors.some((e) => e.error === 'CYCLE' && !!e.message)).toBe(true)

    const edited = await editWorkbook(clean.data, cycleOps, { base: clean.base, clock: CLOCK })
    expect(edited.newErrors.some((e) => e.error === 'CYCLE' && !!e.message)).toBe(true)

    const verified = await verifyWorkbookEdit(clean.data, edited.data, { clock: CLOCK })
    expect(verified.ok).toBe(false)
    expect(verified.newErrors.some((e) => e.error === 'CYCLE')).toBe(true)
    expect(verified.findings.some((f) => f.code === 'NEW_FORMULA_ERROR' && f.severity === 'error')).toBe(true)

    const session = await openWorkbookSession(clean.data, { clock: CLOCK })
    try {
      const applied = session.apply(cycleOps)
      expect(applied.newErrors.some((e) => e.error === 'CYCLE')).toBe(true)
      expect(session.inspect().errors.some((e) => e.error === 'CYCLE')).toBe(true)
      const undone = session.undo()
      expect(undone?.errors).toEqual([])
    } finally {
      session.close()
    }
  })

  it('verifies spilled cells, anchor spill ranges, and orphan cached spill cells in verifyWorkbookEdit (P0.2)', async () => {
    const baseWb = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'Spill', cells: { A1: { formula: 'SEQUENCE(3)' } } }],
    })
    const validEdit = await editWorkbook(baseWb.data, [
      { op: 'setCell', sheet: 'Spill', cell: 'C1', value: 'ok' },
    ], { base: baseWb.base, clock: CLOCK })
    const validCheck = await verifyWorkbookEdit(baseWb.data, validEdit.data, { clock: CLOCK })
    expect(validCheck.ok).toBe(true)
    expect(validCheck.cachedMismatches).toEqual([])

    // 1. Stale cached value in a spilled cell (A2) while anchor A1 value and spill range match
    const staleSpillValueBook = { sheets: [{ name: 'Spill', cells: { A1: { formula: 'SEQUENCE(3)' } } }] }
    const staleSpillValueBytes = (await writeXlsx({
      book: staleSpillValueBook,
      result: {
        sheets: [{
          name: 'Spill',
          cells: {
            A1: { value: 1, spill: 'A1:A3' },
            A2: { value: 999, spillOf: 'A1' },
            A3: { value: 3, spillOf: 'A1' },
          },
        }],
      },
    }, { values: 'require' })).data
    const spillValCheck = await verifyWorkbookEdit(baseWb.data, staleSpillValueBytes, { clock: CLOCK })
    expect(spillValCheck.ok).toBe(false)
    expect(spillValCheck.cachedMismatches.some((m) => m.cell === 'A2' && m.cached === 999 && m.computed === 2)).toBe(true)

    // 2. Anchor spill range mismatch + orphan cached spilled cell (formula now yields SEQUENCE(2), cache still has A1:A3 + A3)
    const shrunkSpillBook = { sheets: [{ name: 'Spill', cells: { A1: { formula: 'SEQUENCE(2)' } } }] }
    const orphanSpillBytes = (await writeXlsx({
      book: shrunkSpillBook,
      result: {
        sheets: [{
          name: 'Spill',
          cells: {
            A1: { value: 1, spill: 'A1:A3' },
            A2: { value: 2, spillOf: 'A1' },
            A3: { value: 3, spillOf: 'A1' },
          },
        }],
      },
    }, { values: 'require' })).data
    const orphanCheck = await verifyWorkbookEdit(baseWb.data, orphanSpillBytes, { clock: CLOCK })
    expect(orphanCheck.ok).toBe(false)
    expect(orphanCheck.cachedMismatches.some((m) => m.cell === 'A1')).toBe(true)
    expect(orphanCheck.cachedMismatches.some((m) => m.cell === 'A3' && m.cached === 3 && m.computed === null)).toBe(true)
    expect(orphanCheck.findings.filter((f) => f.code === 'CACHED_VALUE_MISMATCH' && f.severity === 'error').length).toBeGreaterThanOrEqual(2)
  })

  it('returns ok: false without throwing on corrupt after while keeping InputError on invalid args (P0.3)', async () => {
    const wb = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'S', cells: { A1: { value: 1 } } }],
    })
    const garbage = new Uint8Array([0x01, 0x02, 0x03, 0x04, 0x05])
    const corruptReport = await verifyWorkbookEdit(wb.data, garbage, { clock: CLOCK })
    expect(corruptReport.ok).toBe(false)
    expect(corruptReport.afterBase).toBe(nodeSha256(garbage))
    expect(corruptReport.findings.some((f) => f.severity === 'error' && f.code === 'AFTER_READ_FAILED')).toBe(true)

    // Encrypted after with wrong password also returns ok: false rather than throwing
    const enc = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'S', cells: { A1: { value: 2 } } }],
      password: 'right-pw',
      encryption: FAST_CRYPTO,
    })
    const wrongPwReport = await verifyWorkbookEdit(wb.data, enc.data, { afterPassword: 'wrong-pw', clock: CLOCK })
    expect(wrongPwReport.ok).toBe(false)
    expect(wrongPwReport.afterEncrypted).toBe(true)
    expect(wrongPwReport.findings.some((f) => f.severity === 'error' && f.code === 'AFTER_READ_FAILED')).toBe(true)

    // Invalid argument types and unknown options still reject with InputError
    await expect(verifyWorkbookEdit(wb.data, 'not-bytes' as never)).rejects.toBeInstanceOf(InputError)
    await expect(verifyWorkbookEdit('not-bytes' as never, wb.data)).rejects.toBeInstanceOf(InputError)
    await expect(verifyWorkbookEdit(wb.data, wb.data, { afterPassword: 123 as never })).rejects.toBeInstanceOf(InputError)
    await expect(verifyWorkbookEdit(wb.data, wb.data, { bogus: true } as never)).rejects.toBeInstanceOf(InputError)
  })

  it('detects encryption loss in verifyWorkbookEdit and allows explicit afterPassword: null (P0.4)', async () => {
    const encBefore = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'Vault', cells: { A1: { value: 10 }, B1: { formula: 'A1*2' } } }],
      password: 'pw1',
      encryption: FAST_CRYPTO,
    })
    const plainAfter = await editWorkbook(encBefore.data, [
      { op: 'setCell', sheet: 'Vault', cell: 'A1', value: 12 },
    ], { base: encBefore.base, password: 'pw1', savePassword: null, clock: CLOCK })
    expect(plainAfter.encrypted).toBe(false)

    // Shared password on encrypted before without afterPassword: null flags ENCRYPTION_LOST
    const lostShared = await verifyWorkbookEdit(encBefore.data, plainAfter.data, { password: 'pw1', clock: CLOCK })
    expect(lostShared.ok).toBe(false)
    expect(lostShared.beforeEncrypted).toBe(true)
    expect(lostShared.afterEncrypted).toBe(false)
    expect(lostShared.findings.some((f) => f.code === 'ENCRYPTION_LOST' && f.severity === 'error')).toBe(true)

    // Explicit afterPassword: null opts in to intentional decryption
    const intentional = await verifyWorkbookEdit(encBefore.data, plainAfter.data, { password: 'pw1', afterPassword: null, clock: CLOCK })
    expect(intentional.ok).toBe(true)
    expect(intentional.findings).toEqual([])

    // Explicit afterPassword string when after is unencrypted also flags ENCRYPTION_LOST
    const plainBefore = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'Vault', cells: { A1: { value: 10 }, B1: { formula: 'A1*2' } } }],
    })
    const lostExplicit = await verifyWorkbookEdit(plainBefore.data, plainAfter.data, { afterPassword: 'pw2', clock: CLOCK })
    expect(lostExplicit.ok).toBe(false)
    expect(lostExplicit.findings.some((f) => f.code === 'ENCRYPTION_LOST' && f.severity === 'error')).toBe(true)
  })

  it('tracks WorkbookSession monotonic revision, exact dirty across save/undo/redo/branch, and no-op apply([]) (P0.5)', async () => {
    const wb = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'S', cells: { A1: { value: 1 } } }],
    })
    const session = await openWorkbookSession(wb.data, { clock: CLOCK })
    try {
      // No-op apply([]) at start leaves revision/history/dirty untouched
      const noop0 = session.apply([])
      expect(noop0.operationsApplied).toBe(0)
      expect(noop0.revision).toBe(0)
      expect(session.revision).toBe(0)
      expect(session.dirty).toBe(false)
      expect(session.history).toEqual({ undo: 0, redo: 0 })

      // apply(A) -> save() -> undo() -> redo() => dirty === false
      const a = session.apply([{ op: 'setCell', sheet: 'S', cell: 'A1', value: 10 }])
      expect(a.revision).toBe(1)
      expect(session.dirty).toBe(true)

      const saved = await session.save()
      expect(saved.revision).toBe(1)
      expect(session.dirty).toBe(false)

      const u1 = session.undo()
      expect(u1?.revision).toBe(2)
      expect(session.revision).toBe(2)
      expect(session.dirty).toBe(true)
      expect(session.history).toEqual({ undo: 0, redo: 1 })

      // No-op apply([]) after undo preserves redo stack, revision, and dirty
      const noopAfterUndo = session.apply([])
      expect(noopAfterUndo.revision).toBe(2)
      expect(session.history).toEqual({ undo: 0, redo: 1 })
      expect(session.dirty).toBe(true)

      const r1 = session.redo()
      expect(r1?.revision).toBe(3)
      expect(session.revision).toBe(3)
      expect(session.dirty).toBe(false)

      // undo() -> apply(B) => dirty === true (new state differs from saved state!)
      const u2 = session.undo()
      expect(u2?.revision).toBe(4)
      expect(session.dirty).toBe(true)

      const b = session.apply([{ op: 'setCell', sheet: 'S', cell: 'A1', value: 99 }])
      expect(b.revision).toBe(5)
      expect(session.revision).toBe(5)
      expect(session.dirty).toBe(true)
      expect(session.history).toEqual({ undo: 1, redo: 0 })
    } finally {
      session.close()
    }
  })

  it('protects real keep-carrier names case-insensitively across inspect, create, defineName, and deleteName (P0.6)', async () => {
    const chartFixture = new Uint8Array(await readFile(new URL('./excel/keep/open/chart-values.xlsx', import.meta.url)))
    const kept = await openKept(chartFixture)
    const realCarriers = (kept.book.names ?? []).filter((n) => n.hidden && n.scope === undefined && n.name.toLowerCase().startsWith('_xlcalc.keep.'))
    expect(realCarriers.length).toBeGreaterThan(0)
    const carrierUpper = realCarriers[0].name.toUpperCase()

    // inspectWorkbook hides workbook-scoped keep carriers
    const inspected = await inspectWorkbook(chartFixture, { clock: CLOCK })
    expect(inspected.names.some((n) => n.name.toLowerCase().startsWith('_xlcalc.keep.'))).toBe(false)

    // defineName and deleteName refuse _xlcalc.keep.* and _XLCALC.KEEP.* with InputError
    await expect(editWorkbook(chartFixture, [
      { op: 'defineName', name: '_XLCALC.KEEP.SPOOF', ref: '1' },
    ], { clock: CLOCK })).rejects.toBeInstanceOf(InputError)

    await expect(editWorkbook(chartFixture, [
      { op: 'deleteName', name: carrierUpper },
    ], { clock: CLOCK })).rejects.toBeInstanceOf(InputError)

    await expect(createWorkbook({
      names: [{ name: '_XLCALC.KEEP.BAD', ref: '1' }],
    })).rejects.toBeInstanceOf(InputError)

    // Normal name operations preserve all real keep carriers
    const edited = await editWorkbook(chartFixture, [
      { op: 'defineName', name: 'UserRate', ref: '0.25' },
      { op: 'deleteName', name: 'UserRate' },
    ], { clock: CLOCK })
    const keptAfter = await openKept(edited.data)
    const carriersAfter = (keptAfter.book.names ?? []).filter((n) => n.hidden && n.scope === undefined && n.name.toLowerCase().startsWith('_xlcalc.keep.'))
    expect(carriersAfter.map((n) => n.name)).toEqual(realCarriers.map((n) => n.name))
  })

  it('preserves filtered hidden rows, row/column style inheritance, tables, rules, and sheet-scoped names in copySheet (P0.7)', async () => {
    const bookInput: BookInput = {
      styles: [
        { font: { bold: true } },
        { fill: { color: '#EEEEEE' } },
      ],
      sheets: [
        {
          name: 'Filtered',
          columns: { A: { style: 0, width: 18 } },
          rows: { '2': { style: 1, height: 22 }, '3': { hidden: true } },
          filtered: true,
          autoFilter: { range: 'A1:B4' },
          sort: { range: 'A2:B4', conditions: [{ range: 'B2:B4' }] },
          protection: { sort: true, autoFilter: true },
          validations: [{ range: 'B2:B4', type: 'whole' as const, operator: 'greaterThanOrEqual' as const, formula1: '0' }],
          conditionalFormats: [{ ranges: ['B2:B4'], type: 'cellIs' as const, operator: 'greaterThan' as const, formulas: ['15'], style: { font: { bold: true } } }],
          tables: [{ name: 'Sales', range: 'D1:E3', columns: [{ name: 'Item' }, { name: 'Amount' }] }],
          cells: {
            A1: { value: 'Name' },
            B1: { value: 'Val' },
            A2: { value: 'Keep1' },
            B2: { value: 10 },
            A3: { value: 'HiddenRow' },
            B3: { value: 20 },
            A4: { value: 'Keep2' },
            B4: { value: 30 },
            D1: { value: 'Item' },
            E1: { value: 'Amount' },
            D2: { value: 'Pen' },
            E2: { value: 5 },
            D3: { value: 'Book' },
            E3: { value: 15 },
            F1: { formula: 'SUM(Sales[Amount])' },
            F2: { formula: 'LocalFactor*2' },
          },
        },
        {
          name: 'HiddenSrc',
          hidden: true as const,
          cells: { A1: { value: 'secret' } },
        },
      ],
      names: [
        { name: 'LocalFactor', ref: 'Filtered!$B$2', scope: 'Filtered' },
      ],
    }
    const res = compute(bookInput, { clock: CLOCK })
    const initial = (await writeXlsx({ book: bookInput, result: res }, { values: 'require' })).data

    const edited = await editWorkbook(initial, [
      { op: 'copySheet', sheet: 'Filtered', name: 'Copied' },
      { op: 'copySheet', sheet: 'HiddenSrc', name: 'HiddenCopy' },
    ], { clock: CLOCK })

    const reread = await readXlsx(edited.data)
    const copied = reread.book.sheets.find((s) => s.name === 'Copied')!
    expect(copied).toBeDefined()

    // Hidden filtered row 3 is preserved in place without shifting row 4
    expect(copied.cells.A3?.value).toBe('HiddenRow')
    expect(copied.cells.B3?.value).toBe(20)
    expect(copied.cells.A4?.value).toBe('Keep2')
    expect(copied.cells.B4?.value).toBe(30)
    expect(copied.filtered).toBe(true)
    expect(copied.rows?.['3']?.hidden).toBe(true)
    expect(copied.autoFilter?.range).toBe('A1:B4')
    expect(copied.protection?.sort).toBe(true)
    expect(copied.protection?.autoFilter).toBe(true)
    expect(copied.validations?.length).toBe(1)
    expect(copied.conditionalFormats?.length).toBe(1)

    // Column/row style inheritance is not baked onto plain cells
    expect(copied.columns?.A?.style).toBeDefined()
    expect(copied.cells.A4?.style).toBeUndefined()

    // Table cloned with unique name and formula rewritten to new table
    expect(copied.tables?.length).toBe(1)
    expect(copied.tables![0].name).toBe('Sales_2')
    expect(copied.cells.F1?.formula).toBe('SUM(Sales_2[Amount])')

    // Sheet-scoped name cloned to Copied and rewritten to Copied!$B$2
    const copiedName = (reread.book.names ?? []).find((n) => n.name === 'LocalFactor' && n.scope === 'Copied')
    expect(copiedName).toBeDefined()
    expect(copiedName?.ref).toContain('Copied')

    // Hidden sheet copy preserves hidden state
    const hiddenCopy = reread.book.sheets.find((s) => s.name === 'HiddenCopy')!
    expect(hiddenCopy.hidden).toBe(true)

    const rangeCheck = await readWorkbookRange(edited.data, { sheet: 'Copied', range: 'F1:F2', clock: CLOCK })
    expect(rangeCheck.rows).toEqual([[20], [20]])
  })

  it('isolates caller Uint8Array mutations, handles cached-only extent/formats, and uses system clock for TODAY() (P1.8-P1.10)', async () => {
    // P1.8: mutating input buffer after openWorkbookSession does not corrupt session or saved output
    const created = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'Iso', cells: { A1: { value: 7 }, A2: { formula: 'A1*3' } } }],
    })
    const callerBuf = created.data.slice()
    const session = await openWorkbookSession(callerBuf, { clock: CLOCK })
    callerBuf.fill(0)
    try {
      session.apply([{ op: 'setCell', sheet: 'Iso', cell: 'A1', value: 8 }])
      const saved = await session.save()
      const savedCopy = saved.data.slice()
      saved.data.fill(0)
      expect((await readWorkbookRange(savedCopy, { sheet: 'Iso', range: 'A2', clock: CLOCK })).rows).toEqual([[24]])
    } finally {
      session.close()
    }

    // P1.9: recalculate: false accounts for merges, tables, spill, and resolves numeric numberFormat
    const cachedWb = await createWorkbook({
      clock: CLOCK,
      sheets: [{
        name: 'Cached',
        cells: {
          A1: { value: 12.5, numberFormat: 2 },
          B1: { formula: 'SEQUENCE(3)' },
        },
        merges: ['D1:E5'],
      }],
    })
    const inspectedNoCalc = await inspectWorkbook(cachedWb.data, { recalculate: false })
    expect(inspectedNoCalc.sheets[0].usedRange).toBe('A1:E5')
    const rangeNoCalc = await readWorkbookRange(cachedWb.data, { sheet: 'Cached', range: 'A1:B3', recalculate: false })
    expect(rangeNoCalc.cells.find((c) => c.cell === 'A1')?.numberFormat).toBe('0.00')
    expect(rangeNoCalc.cells.find((c) => c.cell === 'B1')?.spill).toBe('B1:B3')
    expect(rangeNoCalc.cells.find((c) => c.cell === 'B2')).toMatchObject({ value: 2, spillOf: 'B1' })

    // P1.10: TODAY() without explicit clock passes verifyWorkbookEdit cleanly
    const todayBefore = await createWorkbook({
      sheets: [{ name: 'Dates', cells: { A1: { formula: 'TODAY()' }, B1: { value: 1 } } }],
    })
    const todayAfter = await editWorkbook(todayBefore.data, [
      { op: 'setCell', sheet: 'Dates', cell: 'B1', value: 2 },
    ], { base: todayBefore.base })
    const todayVerify = await verifyWorkbookEdit(todayBefore.data, todayAfter.data)
    expect(todayVerify.ok).toBe(true)
    expect(todayVerify.cachedMismatches).toEqual([])
  })

  it('validates nested options, keeps save() atomic with cryptoLimits, and covers P1.14/P1.15 fixes', async () => {
    // P1.14: explicit cells style takes precedence over rows inline style
    const styled = await createWorkbook({
      clock: CLOCK,
      styles: [{ font: { italic: true } }],
      sheets: [{
        name: 'Sty',
        rows: [[{ value: 1, style: { font: { bold: true } } }]],
        cells: { A1: { value: 2, style: 0 } },
      }],
    })
    const styledCell = (await readWorkbookRange(styled.data, { sheet: 'Sty', range: 'A1', clock: CLOCK })).cells[0]
    expect(styledCell.value).toBe(2)
    expect(styledCell.style?.font?.italic).toBe(true)
    expect(styledCell.style?.font?.bold).toBeUndefined()

    // P1.11: nested option validation even on unencrypted books and recalculate: false
    await expect(inspectWorkbook(styled.data, { recalculate: false, cryptoLimits: { nope: 1 } as never })).rejects.toBeInstanceOf(InputError)
    await expect(inspectWorkbook(styled.data, { recalculate: false, clock: { now: 'not-iso', seed: 1 } })).rejects.toBeInstanceOf(InputError)
    await expect(readWorkbookRange(styled.data, { recalculate: false, clock: { now: '2026-02-30T00:00:00Z', seed: 1 } })).rejects.toBeInstanceOf(InputError)
    await expect(createWorkbook({ encryption: { keyBits: 512 as never } })).rejects.toBeInstanceOf(InputError)
    await expect(editWorkbook(styled.data, [], { encryption: { hashAlgorithm: 'MD5' as never } })).rejects.toBeInstanceOf(InputError)

    // P1.13: WorkbookSession.save() atomicity on failure (validation error or close during save) + cryptoLimits passthrough
    const limSession = await openWorkbookSession(styled.data, { clock: CLOCK, cryptoLimits: { maxPackageBytes: 1024 * 1024, maxSpinCount: 5000 } })
    try {
      limSession.apply([{ op: 'setCell', sheet: 'Sty', cell: 'A2', value: 10 }])
      const baseBeforeFailedSave = limSession.base
      await expect(limSession.save({ savePassword: 'pw', encryption: FAST_CRYPTO, locale: 'xx-NOPE' })).rejects.toBeInstanceOf(InputError)
      expect(limSession.base).toBe(baseBeforeFailedSave)
      expect(limSession.encrypted).toBe(false)
      expect(limSession.dirty).toBe(true)

      const savedOk = await limSession.save({ savePassword: 'pw', encryption: FAST_CRYPTO })
      expect(savedOk.encrypted).toBe(true)
      expect(limSession.encrypted).toBe(true)
      expect(limSession.dirty).toBe(false)
      expect(limSession.inspect().encryption?.spinCount).toBe(FAST_CRYPTO.spinCount)

      // Closing mid-save rejects with SESSION_CLOSED without mutating saved state
      limSession.apply([{ op: 'setCell', sheet: 'Sty', cell: 'A3', value: 20 }])
      const baseBeforeClose = limSession.base
      const pendingSave = limSession.save({ encryption: FAST_CRYPTO })
      limSession.close()
      await expect(pendingSave).rejects.toMatchObject({ name: 'AgentError', code: 'SESSION_CLOSED' })
      expect(limSession.base).toBe(baseBeforeClose)
      expect(limSession.dirty).toBe(true)
    } finally {
      limSession.close()
    }

    // P1.15: setColumns/setRows fit validation + conflicts, empty cell ops validation, clear validation, cellCount, sorted changedCells
    const opsWb = await createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'Ops', cells: { A1: { value: 1 }, A2: { value: null } } }],
    })
    expect((await inspectWorkbook(opsWb.data, { clock: CLOCK })).sheets[0].cellCount).toBe(1)

    await expect(editWorkbook(opsWb.data, [{ op: 'setColumns', sheet: 'Ops', columns: 'A', fit: 'yes' as never }])).rejects.toBeInstanceOf(InputError)
    await expect(editWorkbook(opsWb.data, [{ op: 'setColumns', sheet: 'Ops', columns: 'A', fit: true, width: 20 }])).rejects.toBeInstanceOf(InputError)
    await expect(editWorkbook(opsWb.data, [{ op: 'setRows', sheet: 'Ops', rows: '1', fit: true, height: 20 }])).rejects.toBeInstanceOf(InputError)
    await expect(editWorkbook(opsWb.data, [{ op: 'setCell', sheet: 'Missing', cell: 'A1' }])).rejects.toMatchObject({ name: 'AgentError', code: 'SHEET_NOT_FOUND' })
    await expect(editWorkbook(opsWb.data, [{ op: 'setCell', sheet: 'Ops', cell: 'NOTACELL' }])).rejects.toBeInstanceOf(InputError)
    await expect(editWorkbook(opsWb.data, [{ op: 'setRange', sheet: 'Missing', cell: 'A1', values: [] }])).rejects.toMatchObject({ name: 'AgentError', code: 'SHEET_NOT_FOUND' })
    await expect(editWorkbook(opsWb.data, [{ op: 'setFrozenPanes', sheet: 'Ops', clear: true, rows: 0 }])).rejects.toBeInstanceOf(InputError)
    await expect(editWorkbook(opsWb.data, [{ op: 'setAutoFilter', sheet: 'Ops', clear: true, range: 'bad' }])).rejects.toBeInstanceOf(InputError)

    const fitAndOrder = await editWorkbook(opsWb.data, [
      { op: 'setColumns', sheet: 'Ops', columns: 'A', fit: true, hidden: false },
      { op: 'setRows', sheet: 'Ops', rows: '1', fit: true, hidden: false },
      { op: 'setCell', sheet: 'Ops', cell: 'A10', value: 10 },
      { op: 'setCell', sheet: 'Ops', cell: 'A2', value: 2 },
      { op: 'setCell', sheet: 'Ops', cell: 'B1', value: 3 },
    ], { clock: CLOCK })
    expect(fitAndOrder.changedCells.map((c) => c.cell)).toEqual(['B1', 'A2', 'A10'])

    // P1.15: visual metadata follows renameSheet/deleteSheet and undo/redo in WorkbookSession
    const chartFixture = new Uint8Array(await readFile(new URL('./excel/keep/open/chart-values.xlsx', import.meta.url)))
    const visualSession = await openWorkbookSession(chartFixture, { clock: CLOCK })
    try {
      const beforeInspect = visualSession.inspect()
      const chartSheet = beforeInspect.sheets.find((s) => s.charts.length > 0)!
      expect(chartSheet).toBeDefined()
      const chartCount = chartSheet.charts.length

      visualSession.apply([{ op: 'renameSheet', sheet: chartSheet.name, name: 'RenamedCharts' }])
      expect(visualSession.inspect().sheets.find((s) => s.name === 'RenamedCharts')?.charts.length).toBe(chartCount)

      visualSession.undo()
      expect(visualSession.inspect().sheets.find((s) => s.name === chartSheet.name)?.charts.length).toBe(chartCount)

      visualSession.apply([
        { op: 'addSheet', name: 'Spare' },
        { op: 'deleteSheet', sheet: chartSheet.name },
        { op: 'addSheet', name: chartSheet.name },
      ])
      expect(visualSession.inspect().sheets.find((s) => s.name === chartSheet.name)?.charts).toEqual([])
    } finally {
      visualSession.close()
    }
  })
})

it('reports an unreadable before and detects loss with a separate opening password', async () => {
  const clean = await createWorkbook()
  const bad = await verifyWorkbookEdit(Uint8Array.of(1, 2), clean.data)
  expect(bad.ok).toBe(false)
  expect(bad.findings[0]?.code).toBe('BEFORE_READ_FAILED')
  const enc = await createWorkbook({ password: 'pass', encryption: FAST_CRYPTO })
  expect((await verifyWorkbookEdit(enc.data, clean.data, { beforePassword: 'pass' })).ok).toBe(false)
})

it('only commits a saved revision when its destination accepts it', async () => {
  const file = await createWorkbook({ sheets: [{ name: 'S', cells: { A1: { value: 'start' } } }] })
  const s = await openWorkbookSession(file.data)
  try {
    s.apply([{ op: 'setCell', sheet: 'S', cell: 'B1', value: 'finish' }])
    const copy = await s.save({ commitState: false })
    expect(copy.base).not.toBe(file.base)
    expect(s.base).toBe(file.base)
    await expect(s.save({ persist: async () => { throw new Error('disk full') } })).rejects.toThrow('disk full')
    expect(s.dirty).toBe(true)
    expect(s.base).toBe(file.base)
    const saved = await s.save({ persist: async bytes => { expect(nodeSha256(bytes)).toBe(copy.base) } })
    expect(s.base).toBe(saved.base)
    expect(s.dirty).toBe(false)
    expect(s.search({ query: 'finish' }).cells[0]?.cell).toBe('B1')
    const { searchWorkbook } = await import('../src/agent.js')
    expect((await searchWorkbook(saved.data, { query: 'sta*', wildcards: true })).cells[0]?.cell).toBe('A1')
  } finally { s.close() }
})

it('does not silently replace stored connection values with errors on copySheet', async () => {
  const book = { sheets: [{ name: 'S', cells: { A1: { formula: 'CUBEVALUE("Sales","Amount")' } } }] }
  const cached = { sheets: [{ name: 'S', cells: { A1: { value: 7 } } }] }
  const file = await writeXlsx({ book, result: compute(book, { cached }) }, { values: 'require' })
  const session = await openWorkbookSession(file.data)
  try {
    expect(() => session.apply([{ op: 'copySheet', sheet: 'S', name: 'Copy' }])).toThrow(/held value/)
    expect(session.inspect().sheets.map(sheet => sheet.name)).toEqual(['S'])
    expect(session.readRange({ sheet: 'S', range: 'A1' }).rows).toEqual([[7]])
  } finally { session.close() }
})
