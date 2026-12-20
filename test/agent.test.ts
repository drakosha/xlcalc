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
import { InputError } from '../src/index.js'
import { CryptoError, isEncryptedWorkbook } from '../src/xlsx-crypto.js'
import { writeXlsx } from '../src/xlsx.js'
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

    // Undo batch 1 (now redo stack has 1 entry)
    const undone = session.undo()
    expect(undone).not.toBeNull()
    expect(undone?.sheets).toEqual(['Plan'])
    expect(session.revision).toBe(0)
    expect(session.history).toEqual({ undo: 0, redo: 1 })
    expect(session.readRange({ sheet: 'Plan', range: 'A3' }).rows).toEqual([[30]])

    // Failing batch MUST roll back completely AND preserve redo stack
    expect(() =>
      session.apply([
        { op: 'setCell', sheet: 'Plan', cell: 'A1', value: 999 },
        { op: 'deleteSheet', sheet: 'Plan' },
      ]),
    ).toThrow(AgentError)
    expect(session.revision).toBe(0)
    expect(session.history).toEqual({ undo: 0, redo: 1 })
    expect(session.readRange({ sheet: 'Plan', range: 'A1:A3' }).rows).toEqual([[10], [20], [30]])

    // Redo batch 1 still works after rolled-back batch!
    const redone = session.redo()
    expect(redone).not.toBeNull()
    expect(redone?.sheets).toEqual(['Plan', 'Extra'])
    expect(session.revision).toBe(1)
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
})
