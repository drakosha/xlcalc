/**
 * Tests for the opt-in `xlcalc/agent` subpath: catalog/schema generation, workbook creation,
 * inspection, range reading, search, preview, editing (with carrier preservation, encryption,
 * stale-base and invalid-patch refusal), verification, and stateful agent sessions.
 */
import { describe, expect, it } from 'vitest'
import { CalcError } from '../src/index.js'
import { writeXlsx } from '../src/xlsx.js'
import {
  CryptoError,
  InputError,
  createWorkbook,
  editWorkbook,
  getWorkbookOperations,
  getWorkbookPatchSchema,
  inspectWorkbook,
  inspectWorkbookEncryption,
  isEncryptedWorkbook,
  openWorkbookAgentSession,
  previewWorkbookEdit,
  readWorkbookRange,
  searchWorkbook,
  verifyWorkbookEdit,
} from '../src/agent.js'

describe('xlcalc/agent', () => {
  it('exposes operations catalog and JSON Schema 2020-12 with filtering and validation', () => {
    const ops = getWorkbookOperations()
    expect(ops.length).toBe(23)
    expect(ops.map((o) => o.name)).toContain('setCells')
    expect(ops.map((o) => o.name)).toContain('setNames')
    expect(ops.map((o) => o.name)).toContain('deleteTable')

    const full = getWorkbookPatchSchema() as {
      $schema: string
      $defs: Record<string, unknown>
      properties: { changes: { items: { oneOf: unknown[] } } }
    }
    expect(full.$schema).toBe('https://json-schema.org/draft/2020-12/schema')
    expect(Object.keys(full.$defs).length).toBe(23)
    expect(full.properties.changes.items.oneOf.length).toBe(23)

    const subset = getWorkbookPatchSchema(['setCells', 'renameSheet']) as {
      $defs: Record<string, unknown>
      properties: { changes: { items: { oneOf: unknown[] } } }
    }
    expect(Object.keys(subset.$defs).sort()).toEqual(['renameSheet', 'setCells'])
    expect(subset.properties.changes.items.oneOf.length).toBe(2)

    expect(() => getWorkbookPatchSchema([])).toThrow(InputError)
    expect(() => getWorkbookPatchSchema(['nope'])).toThrow(InputError)
  })

  it('round-trips create, inspect, preview, edit, read, search, and verify with non-core functions', async () => {
    const bytes = await createWorkbook({
      styles: [{ font: { bold: true } }],
      sheets: [
        {
          name: 'Data',
          cells: {
            A1: { value: 'Item', style: 0 },
            B1: { value: 'Category', style: 0 },
            C1: { value: 'Amount', style: 0 },
            A2: { value: 'Apple' },
            B2: { value: 'Fruit' },
            C2: { value: 10 },
            A3: { value: 'Carrot' },
            B3: { value: 'Veg' },
            C3: { value: 20 },
            A4: { value: 'Pear' },
            B4: { value: 'Fruit' },
            C4: { value: 15 },
            E1: { value: 'FruitTotal' },
            E2: { formula: 'SUMIFS(C2:C4,B2:B4,"Fruit")' },
            E3: { formula: 'XLOOKUP("Carrot",A2:A4,C2:C4)' },
          },
        },
      ],
      names: [{ name: 'TaxRate', ref: '0.1' }],
    })

    expect(isEncryptedWorkbook(bytes)).toBe(false)

    const initial = await inspectWorkbook(bytes)
    expect(initial.base).toMatch(/^[0-9a-f]{64}$/)
    expect(initial.encrypted).toBe(false)
    expect(initial.encryption).toBeNull()
    expect(initial.sheets.length).toBe(1)
    expect(initial.sheets[0].name).toBe('Data')
    expect(initial.sheets[0].usedRange).toBe('A1:E4')
    expect(initial.sheets[0].formulaCount).toBe(2)
    expect(initial.sheets[0].errorCount).toBe(0)
    expect(initial.names.map((n) => n.name)).toEqual(['TaxRate'])

    const range = await readWorkbookRange(bytes, {
      sheet: 'Data',
      range: 'E2:E3',
      fields: ['value', 'formula'],
    })
    expect(range.base).toBe(initial.base)
    expect(range.cells).toEqual([
      { sheet: 'Data', cell: 'E2', value: 25, formula: 'SUMIFS(C2:C4,B2:B4,"Fruit")' },
      { sheet: 'Data', cell: 'E3', value: 20, formula: 'XLOOKUP("Carrot",A2:A4,C2:C4)' },
    ])

    const search = await searchWorkbook(bytes, { query: 'Fruit', in: 'text' })
    expect(search.cells.map((c) => c.cell)).toEqual(['E1', 'B2', 'B4'])

    const patch = {
      base: initial.base,
      changes: [
        { op: 'setCells' as const, edits: [{ sheet: 'Data', cell: 'C4', input: { value: 30 } }] },
        { op: 'patchCells' as const, patches: [{ sheet: 'Data', cell: 'E2', set: { style: { font: { bold: true } }, numberFormat: '#,##0.00' } }] },
        { op: 'setLayout' as const, edits: [{ sheet: 'Data', columns: 'E', set: { width: 16 } }] },
        { op: 'mergeCells' as const, sheet: 'Data', range: 'A6:B6' },
        { op: 'insertSheet' as const, name: 'Summary' },
        { op: 'renameSheet' as const, sheet: 'Summary', name: 'Totals' },
        { op: 'setCells' as const, edits: [{ sheet: 'Totals', cell: 'A1', input: { formula: 'Data!E2*(1+TaxRate)' } }] },
      ],
    }

    const preview = await previewWorkbookEdit(bytes, patch)
    expect(preview.beforeSheets).toEqual(['Data'])
    expect(preview.afterSheets).toEqual(['Data', 'Totals'])
    expect(preview.totalChanges).toBeGreaterThan(0)
    expect(preview.diagnostics).toEqual([])

    const edited = await editWorkbook(bytes, patch)
    expect(edited.changed).toBe(true)
    expect(edited.strategy).toBe('keep')
    expect(edited.base).not.toBe(initial.base)
    expect(edited.diagnostics).toEqual([])

    const afterRange = await readWorkbookRange(edited.bytes, {
      sheet: 'Data',
      range: 'E2:E2',
      fields: ['value', 'text', 'style', 'numberFormat'],
    })
    expect(afterRange.cells[0].value).toBe(40)
    expect(afterRange.cells[0].text).toBe('40.00')
    expect(afterRange.cells[0].numberFormat).toBe(4)
    expect(afterRange.cells[0].style).toBeTypeOf('number')

    const totalRange = await readWorkbookRange(edited.bytes, {
      sheet: 'Totals',
      range: 'A1:A1',
      fields: ['value', 'formula'],
    })
    expect(totalRange.cells[0].value).toBe(44)

    const afterInspect = await inspectWorkbook(edited.bytes)
    expect(afterInspect.sheets.map((s) => s.name)).toEqual(['Data', 'Totals'])
    expect(afterInspect.sheets[0].merges).toEqual(['A6:B6'])

    const verify = await verifyWorkbookEdit(bytes, edited.bytes)
    expect(verify.ok).toBe(true)
    expect(verify.newErrors).toEqual([])
    expect(verify.cachedMismatches).toEqual([])
    expect(verify.beforeBase).toBe(initial.base)
    expect(verify.afterBase).toBe(edited.base)
    expect(verify.encrypted).toEqual({ before: false, after: false })
  })

  it('refuses stale base and invalid patch operations', async () => {
    const bytes = await createWorkbook({
      sheets: [{ name: 'S1', cells: { A1: { value: 1 } } }],
    })
    const info = await inspectWorkbook(bytes)

    await expect(
      editWorkbook(bytes, {
        base: '0'.repeat(64),
        changes: [{ op: 'setCells', edits: [{ sheet: 'S1', cell: 'A1', input: { value: 2 } }] }],
      }),
    ).rejects.toThrow(InputError)

    await expect(
      previewWorkbookEdit(bytes, {
        base: '0'.repeat(64),
        changes: [],
      }),
    ).rejects.toThrow(InputError)

    await expect(
      editWorkbook(bytes, {
        base: info.base,
        changes: [{ op: 'notARealOp' } as never],
      }),
    ).rejects.toThrow(InputError)
  })

  it('preserves hidden _xlcalc.keep.* carrier names when calling setNames', async () => {
    const bytes = await createWorkbook({
      sheets: [
        {
          name: 'S1',
          cells: {
            A1: { value: 10 },
            B1: { formula: 'A1*Rate' },
          },
        },
      ],
      names: [{ name: 'Rate', ref: '2' }],
    })
    const info = await inspectWorkbook(bytes)
    expect(info.names.map((n) => n.name)).toEqual(['Rate'])

    const edited = await editWorkbook(bytes, {
      base: info.base,
      changes: [
        {
          op: 'setNames',
          names: [{ name: 'Rate', ref: '5' }, { name: 'Bonus', ref: '3' }],
        },
      ],
    })
    expect(edited.strategy).toBe('keep')

    const after = await inspectWorkbook(edited.bytes)
    expect(after.names.map((n) => n.name).sort()).toEqual(['Bonus', 'Rate'])
    const cell = await readWorkbookRange(edited.bytes, { sheet: 'S1', range: 'B1:B1', fields: ['value'] })
    expect(cell.cells[0].value).toBe(50)
  })

  it('supports password-protected workbooks and detects new formula errors in verifyWorkbookEdit', async () => {
    const bytes = await createWorkbook({
      password: 'open-secret',
      encryptOptions: { spinCount: 1000 },
      sheets: [{ name: 'Sec', cells: { A1: { value: 10 }, B1: { value: 2 }, C1: { formula: 'A1/B1' } } }],
    })

    expect(isEncryptedWorkbook(bytes)).toBe(true)
    expect(inspectWorkbookEncryption(bytes).scheme).toBe('agile')

    const locked = await inspectWorkbook(bytes)
    expect(locked.encrypted).toBe(true)
    expect(locked.encryption?.scheme).toBe('agile')
    expect(locked.sheets).toEqual([])

    await expect(inspectWorkbook(bytes, { password: 'wrong' })).rejects.toThrow(CryptoError)
    await expect(readWorkbookRange(bytes, { sheet: 'Sec' })).rejects.toThrow(InputError)

    const unlocked = await inspectWorkbook(bytes, { password: 'open-secret' })
    expect(unlocked.sheets[0].name).toBe('Sec')

    const reencrypted = await editWorkbook(
      bytes,
      {
        base: unlocked.base,
        changes: [{ op: 'setCells', edits: [{ sheet: 'Sec', cell: 'B1', input: { value: 0 } }] }],
      },
      { password: 'open-secret', savePassword: 'save-secret', encryptOptions: { spinCount: 1000 } },
    )
    expect(isEncryptedWorkbook(reencrypted.bytes)).toBe(true)

    const verify = await verifyWorkbookEdit(bytes, reencrypted.bytes, {
      beforePassword: 'open-secret',
      afterPassword: 'save-secret',
    })
    expect(verify.ok).toBe(false)
    expect(verify.encrypted).toEqual({ before: true, after: true })
    expect(verify.newErrors.length).toBe(1)
    expect(verify.newErrors[0].code).toBe('DIV0')
    expect(verify.newErrors[0].error).toBe('#DIV/0!')
  })

  it('supports stateful openWorkbookAgentSession with applyChanges, undo, redo, rollback, and save', async () => {
    const bytes = await createWorkbook({
      sheets: [{ name: 'Main', cells: { A1: { value: 1 }, B1: { formula: 'A1*10' } } }],
      names: [{ name: 'K', ref: '2' }],
    })

    const session = await openWorkbookAgentSession(bytes)
    expect(session.revision).toBe(0)
    expect(session.inspect().sheets[0].name).toBe('Main')

    const res1 = session.applyChanges([
      { op: 'setCells', edits: [{ sheet: 'Main', cell: 'A1', input: { value: 3 } }] },
      { op: 'insertSheet', name: 'Notes' },
    ])
    expect(res1.revision).toBeGreaterThan(0)
    expect(session.readRange({ sheet: 'Main', range: 'B1:B1', fields: ['value'] }).cells[0].value).toBe(30)
    expect(session.inspect().sheets.map((s) => s.name)).toEqual(['Main', 'Notes'])

    // Failed mixed batch rolls back workbook state cleanly
    expect(() =>
      session.applyChanges([
        { op: 'setCells', edits: [{ sheet: 'Main', cell: 'A1', input: { value: 99 } }] },
        { op: 'deleteSheet', sheet: 'NoSuchSheet' },
      ]),
    ).toThrow(InputError)
    expect(session.readRange({ sheet: 'Main', range: 'A1:A1', fields: ['value'] }).cells[0].value).toBe(3)
    expect(session.readRange({ sheet: 'Main', range: 'B1:B1', fields: ['value'] }).cells[0].value).toBe(30)
    expect(session.inspect().sheets.map((s) => s.name)).toEqual(['Main', 'Notes'])

    expect(session.undo()).toBe(true)
    expect(session.readRange({ sheet: 'Main', range: 'B1:B1', fields: ['value'] }).cells[0].value).toBe(10)
    expect(session.inspect().sheets.map((s) => s.name)).toEqual(['Main'])
    expect(session.undo()).toBe(false)

    expect(session.redo()).toBe(true)
    expect(session.readRange({ sheet: 'Main', range: 'B1:B1', fields: ['value'] }).cells[0].value).toBe(30)
    expect(session.inspect().sheets.map((s) => s.name)).toEqual(['Main', 'Notes'])
    expect(session.redo()).toBe(false)

    // setNames inside session preserves carriers on save
    session.applyChanges([{ op: 'setNames', names: [{ name: 'K', ref: '7' }] }])
    const saved = await session.save()
    expect(saved.changed).toBe(true)
    expect(saved.strategy).toBe('keep')
    expect((await inspectWorkbook(saved.bytes)).names.map((n) => n.name)).toEqual(['K'])
    session.close()
  })

  it('rolls back mixed batches cleanly past 100 steps and undoes/redoes atomically', async () => {
    const bytes = await createWorkbook({
      sheets: [{ name: 'Main', cells: { A1: { value: 0 }, B1: { formula: 'A1*2' } } }],
    })
    const session = await openWorkbookAgentSession(bytes)
    for (let i = 1; i <= 105; i++) {
      session.applyChanges([{ op: 'setCells', edits: [{ sheet: 'Main', cell: 'A1', input: { value: i } }] }])
    }
    expect(session.readRange({ sheet: 'Main', range: 'A1:B1', fields: ['value'] }).cells.map((c) => c.value)).toEqual([105, 210])

    // Failing mixed batch after 105 steps must roll back 100% of cell and structure changes
    expect(() =>
      session.applyChanges([
        { op: 'setCells', edits: [{ sheet: 'Main', cell: 'A1', input: { value: 999 } }] },
        { op: 'insertSheet', name: 'TempSheet' },
        { op: 'deleteSheet', sheet: 'DoesNotExist' },
      ]),
    ).toThrow(InputError)

    expect(session.readRange({ sheet: 'Main', range: 'A1:B1', fields: ['value'] }).cells.map((c) => c.value)).toEqual([105, 210])
    expect(session.inspect().sheets.map((s) => s.name)).toEqual(['Main'])

    // Undo all 105 batches atomically back to 0
    for (let i = 104; i >= 0; i--) {
      expect(session.undo()).toBe(true)
      expect(session.readRange({ sheet: 'Main', range: 'A1:A1', fields: ['value'] }).cells[0].value).toBe(i)
    }
    expect(session.undo()).toBe(false)

    // Redo back to 105
    for (let i = 1; i <= 105; i++) {
      expect(session.redo()).toBe(true)
    }
    expect(session.readRange({ sheet: 'Main', range: 'A1:B1', fields: ['value'] }).cells.map((c) => c.value)).toEqual([105, 210])
    expect(session.redo()).toBe(false)
    session.close()
  })

  it('keeps redo stack intact when a mixed batch fails after undo()', async () => {
    const bytes = await createWorkbook({
      sheets: [{ name: 'Main', cells: { A1: { value: 1 } } }],
    })
    const session = await openWorkbookAgentSession(bytes)
    session.applyChanges([
      { op: 'setCells', edits: [{ sheet: 'Main', cell: 'A1', input: { value: 10 } }] },
      { op: 'insertSheet', name: 'AddedByA' },
    ])
    expect(session.undo()).toBe(true)
    expect(session.readRange({ sheet: 'Main', range: 'A1:A1', fields: ['value'] }).cells[0].value).toBe(1)
    expect(session.inspect().sheets.map((s) => s.name)).toEqual(['Main'])

    const revBeforeFail = session.revision
    expect(() =>
      session.applyChanges([
        { op: 'setCells', edits: [{ sheet: 'Main', cell: 'A1', input: { value: 777 } }] },
        { op: 'deleteSheet', sheet: 'MissingSheet' },
      ]),
    ).toThrow(InputError)

    expect(session.revision).toBe(revBeforeFail)
    expect(session.readRange({ sheet: 'Main', range: 'A1:A1', fields: ['value'] }).cells[0].value).toBe(1)

    // Redo must restore A (10 + AddedByA), never the failed B_ok (777)
    expect(session.redo()).toBe(true)
    expect(session.readRange({ sheet: 'Main', range: 'A1:A1', fields: ['value'] }).cells[0].value).toBe(10)
    expect(session.inspect().sheets.map((s) => s.name)).toEqual(['Main', 'AddedByA'])
    session.close()
  })

  it('detects new #CYCLE! errors, missing cached <v> values, corrupt workbooks, and unencrypted afterPassword in verifyWorkbookEdit', async () => {
    const before = await createWorkbook({
      sheets: [{ name: 'S1', cells: { A1: { value: 5 }, B1: { formula: 'A1*2' } } }],
    })
    const info = await inspectWorkbook(before)

    // Introduce a circular reference
    const cyclic = await editWorkbook(before, {
      base: info.base,
      changes: [
        {
          op: 'setCells',
          edits: [
            { sheet: 'S1', cell: 'A1', input: { formula: 'B1+1' } },
            { sheet: 'S1', cell: 'B1', input: { formula: 'A1+1' } },
          ],
        },
      ],
    })
    const cycleInspect = await inspectWorkbook(cyclic.bytes)
    expect(cycleInspect.sheets[0].errorCount).toBe(2)

    const cycleVerify = await verifyWorkbookEdit(before, cyclic.bytes)
    expect(cycleVerify.ok).toBe(false)
    expect(cycleVerify.afterSheets[0].errorCount).toBe(2)
    expect(cycleVerify.newErrors.map((e) => `${e.cell}:${e.code}`).sort()).toEqual(['A1:CYCLE', 'B1:CYCLE'])
    expect(cycleVerify.newErrors[0].error).toBe('#CYCLE!')

    // Workbook with omitted cached <v> tags
    const noCache = await writeXlsx(
      { book: { sheets: [{ name: 'S1', cells: { A1: { value: 5 }, B1: { formula: 'A1*2' } } }] } },
      { values: 'omit' },
    )
    const missingCacheVerify = await verifyWorkbookEdit(before, noCache.data)
    expect(missingCacheVerify.ok).toBe(false)
    expect(missingCacheVerify.cachedMismatches).toEqual([
      { sheet: 'S1', cell: 'B1', cached: null, computed: 10 },
    ])

    // Corrupt afterData returns structured { ok: false } instead of throwing
    const corrupt = new Uint8Array([0x01, 0x02, 0x03, 0x04])
    const corruptVerify = await verifyWorkbookEdit(before, corrupt)
    expect(corruptVerify.ok).toBe(false)
    expect(corruptVerify.beforeSheets.length).toBe(1)
    expect(corruptVerify.afterSheets).toEqual([])
    expect(corruptVerify.diagnostics.some((d) => d.kind === 'verify' && d.side === 'after' && d.code === 'open_failed')).toBe(true)

    // afterPassword on plaintext afterData sets ok: false with diagnostic
    const plainAfterVerify = await verifyWorkbookEdit(before, before, { afterPassword: 'expected-secret' })
    expect(plainAfterVerify.ok).toBe(false)
    expect(plainAfterVerify.diagnostics.some((d) => d.kind === 'verify' && d.side === 'after' && d.code === 'unencrypted_after')).toBe(true)
  })

  it('rejects reserved carrier names case-insensitively, validates setNames shapes, and exposes accurate schemas', async () => {
    const schema = getWorkbookPatchSchema(['setNames', 'patchCells']) as {
      $defs: {
        setNames: { properties: { names: { items: { properties: Record<string, unknown> } } } }
        patchCells: { properties: { patches: { items: { oneOf?: unknown[] } } } }
      }
    }
    expect('comment' in schema.$defs.setNames.properties.names.items.properties).toBe(false)
    expect(schema.$defs.patchCells.properties.patches.items.oneOf).toEqual([
      { required: ['cell'] },
      { required: ['range'] },
    ])

    const bytes = await createWorkbook({
      sheets: [{ name: 'S1', cells: { A1: { value: 1 } } }],
    })
    const info = await inspectWorkbook(bytes)

    // Case-insensitive and unhidden global carrier names must be rejected
    await expect(
      editWorkbook(bytes, {
        base: info.base,
        changes: [{ op: 'setNames', names: [{ name: '_XLCALC.KEEP.spoof', ref: '1' }] }],
      }),
    ).rejects.toThrow(InputError)

    await expect(
      editWorkbook(bytes, {
        base: info.base,
        changes: [{ op: 'setNames', names: [{ name: '_xlcalc.keep.unhidden', ref: '1', hidden: false }] }],
      }),
    ).rejects.toThrow(InputError)

    // Invalid types and extra keys in setNames throw InputError (never raw TypeError)
    await expect(
      editWorkbook(bytes, {
        base: info.base,
        changes: [{ op: 'setNames', names: 'not-an-array' as never }],
      }),
    ).rejects.toThrow(InputError)

    await expect(
      editWorkbook(bytes, {
        base: info.base,
        changes: [{ op: 'setNames', names: [{ name: 'Ok', ref: '1', comment: 'bad' } as never] }],
      }),
    ).rejects.toThrow(InputError)

    await expect(
      editWorkbook(bytes, {
        base: info.base,
        changes: [{ op: 'setNames', names: [], extra: 1 } as never],
      }),
    ).rejects.toThrow(InputError)

    // Sheet-scoped names are not system carriers and remain visible in inspectWorkbook
    const localEdit = await editWorkbook(bytes, {
      base: info.base,
      changes: [{ op: 'setNames', names: [{ name: '_xlcalc.keep.local', ref: '42', scope: 'S1', hidden: true }] }],
    })
    const localInfo = await inspectWorkbook(localEdit.bytes)
    expect(localInfo.names.map((n) => `${n.scope}!${n.name}`)).toEqual(['S1!_xlcalc.keep.local'])
  })

  it('supports setLayout AutoFit (fit: true) in editWorkbook and openWorkbookAgentSession', async () => {
    const bytes = await createWorkbook({
      sheets: [{ name: 'S1', cells: { A1: { value: 'A very long header text for AutoFit' } } }],
    })
    const info = await inspectWorkbook(bytes)

    const edited = await editWorkbook(bytes, {
      base: info.base,
      changes: [
        { op: 'setCells', edits: [{ sheet: 'S1', cell: 'B1', input: { value: 'Another wide column value' } }] },
        { op: 'setLayout', edits: [{ sheet: 'S1', columns: 'A:B', fit: true }, { sheet: 'S1', rows: '1', fit: true }] },
      ],
    })
    expect(edited.changed).toBe(true)

    const session = await openWorkbookAgentSession(bytes)
    const applied = session.applyChanges([
      { op: 'setLayout', edits: [{ sheet: 'S1', columns: 'A', fit: true }] },
    ])
    expect(applied.layout).toContain('S1')
    session.close()
  })

  it('prevents silent encryption downgrade, rejects option typos and encryptOptions.password, and guards buffer mutation, baseRevision, and close()', async () => {
    const plain = await createWorkbook({
      sheets: [{ name: 'S1', cells: { A1: { value: 1 } } }],
      calcLimits: { formulas: 100 },
    })
    const encrypted = await createWorkbook({
      password: 'top-secret',
      encryptOptions: { spinCount: 1000 },
      sheets: [{ name: 'S1', cells: { A1: { value: 1 } } }],
    })
    const encInfo = await inspectWorkbook(encrypted, { password: 'top-secret' })

    // Typos and password override inside encryptOptions must throw InputError
    await expect(
      editWorkbook(encrypted, { base: encInfo.base, changes: [] }, { password: 'top-secret', savePasswrod: 'typo' } as never),
    ).rejects.toThrow(InputError)

    await expect(
      createWorkbook({ password: 'a', encryptOptions: { password: 'b' } as never }),
    ).rejects.toThrow(InputError)

    // Silent encryption downgrade refused by default
    await expect(
      editWorkbook(encrypted, { base: encInfo.base, changes: [] }, { password: 'top-secret' }),
    ).rejects.toThrow(InputError)

    // Explicit allowDecryptSave: true permits saving unencrypted
    const decryptedEdit = await editWorkbook(
      encrypted,
      { base: encInfo.base, changes: [{ op: 'setCells', edits: [{ sheet: 'S1', cell: 'A1', input: { value: 2 } }] }] },
      { password: 'top-secret', allowDecryptSave: true },
    )
    expect(isEncryptedWorkbook(decryptedEdit.bytes)).toBe(false)

    // Same protection in openWorkbookAgentSession.save()
    const encSession = await openWorkbookAgentSession(encrypted, { password: 'top-secret' })
    await expect(encSession.save()).rejects.toThrow(InputError)
    const decSaved = await encSession.save({ allowDecryptSave: true })
    expect(isEncryptedWorkbook(decSaved.bytes)).toBe(false)
    encSession.close()

    // Mutating caller buffer after opening session must not corrupt save()
    const mutableBuf = plain.slice()
    const session = await openWorkbookAgentSession(mutableBuf)
    mutableBuf.fill(0)
    session.applyChanges([{ op: 'setCells', edits: [{ sheet: 'S1', cell: 'A1', input: { value: 42 } }] }], { baseRevision: 0 })
    expect(() =>
      session.applyChanges([{ op: 'setCells', edits: [{ sheet: 'S1', cell: 'A1', input: { value: 43 } }] }], { baseRevision: 0 }),
    ).toThrow(CalcError)
    const savedAfterMutation = await session.save()
    expect(savedAfterMutation.strategy).toBe('keep')
    expect((await readWorkbookRange(savedAfterMutation.bytes, { sheet: 'S1', range: 'A1:A1', fields: ['value'] })).cells[0].value).toBe(42)

    // Use-after-close throws CalcError('closed')
    session.close()
    session.close() // idempotent
    expect(() => session.inspect()).toThrow(CalcError)
    expect(() => session.applyChanges([])).toThrow(CalcError)
    expect(() => session.undo()).toThrow(CalcError)
    expect(() => session.redo()).toThrow(CalcError)
    await expect(session.save()).rejects.toThrow(CalcError)
  })
})
