/**
 * What a call does not take is refused, not ignored (`src/strict-args.ts`): an options object or a callback past a
 * method's or a function's own arguments is an `InputError` naming the call that takes those options, and so is an
 * unknown field of a session call's options; an array, a number or undefined past them passes, as `map` gives a callback
 * its index and array. Every method of the three kinds of session and of both calculators, every function of the root,
 * `xlcalc/a1`, `xlcalc/xlsx`, `xlcalc/csv` and `xlcalc/worker`. With closures and eval.
 */
import { afterAll, describe, expect, it } from 'vitest'
import * as root from '../src/index.js'
import { compute, createInlineCalc, createSession, InputError, parseCell, toInvariant, toLocal, type AsyncSession, type BookInput, type Execution } from '../src/index.js'
import * as a1 from '../src/a1.js'
import * as text from '../src/text.js'
import * as xlsx from '../src/xlsx.js'
import * as keep from '../src/xlsx-keep.js'
import * as xls from '../src/xls.js'
import * as xlsConnections from '../src/xls-connections.js'
import * as xlsb from '../src/xlsb.js'
import * as xlsxPrint from '../src/xlsx-print.js'
import * as xlsxCharts from '../src/xlsx-charts.js'
import * as xlsxDrawingml from '../src/xlsx-drawingml.js'
import * as xlsxCrypto from '../src/xlsx-crypto.js'
import * as agent from '../src/agent.js'
import * as csv from '../src/csv.js'
import * as locales from '../src/locales.js'
import * as worker from '../src/worker/index.js'
import * as functionText from '../src/function-text/index.js'
import * as typedEntry from '../src/typed-entry.js'
import * as regex from '../src/regex/index.js'
import * as tableStyles from '../src/table-styles.js'
import * as pivot from '../src/pivot/index.js'
import * as core from '../src/core.js'
import * as groups from '../src/groups/index.js'
import { ruRU } from '../src/locales/ru-RU.js'
import { CLOCK } from './async-books.js'
import { closeCalcs, keptPool, KINDS, opener } from './session-kinds.js'

afterAll(closeCalcs)

const book = (): BookInput => ({ styles: [{ font: { bold: true } }], sheets: [{ name: 'S', cells: { A1: { value: 2 }, A2: { formula: 'A1*21' } } }] })

/** The arguments each method of a synchronous session takes (`Session`). */
const SESSION: Record<string, number> = {
  applyChanges: 2, previewChanges: 2, readCells: 2, findCells: 3, replaceInCells: 4, getDependents: 2, summarizeRanges: 2,
  setCells: 2, replaceCells: 2, clearCells: 3, patchCells: 2, setCellText: 4, previewCellText: 4, setCellTexts: 2, previewCellTexts: 2, pasteText: 4, previewPasteText: 4, fillCellText: 4, previewFillCellText: 4, setNames: 2, setExternalBooks: 2, setClock: 2, refreshConnections: 2, settleConnections: 0, editStructure: 2, setStyles: 2, setLayout: 2,
  getBook: 0, getLayout: 0, getUsedRange: 1, getAutoFilterRange: 1, getEnd: 3, getAutoSum: 2, getNamesFromSelection: 3, getSpecialCells: 3, getWorkbookStatistics: 1, explain: 3, getCells: 2, copyText: 3, getValues: 3, getCell: 2, getViewport: 3, getCellIssue: 2, getValidation: 2, validateEntry: 3,
  getResult: 0, getSnapshot: 0, getHash: 0, undo: 1, redo: 1, subscribe: 1, close: 0,
}

/** An asynchronous session's (`AsyncSession`): the calls that compute take a call's options too. */
const ASYNC: Record<string, number> = { ...SESSION, settleConnections: 1, validateEntry: 4, getResult: 1, getSnapshot: 1, getHash: 1, getCells: 3 }

const GETCELLS = new InputError('getCells', 'takes 2 arguments, got an object as argument 3 (formulaLocal is an option of getViewport)')

describe('a session takes no options a method does not', () => {
  it("each method of a synchronous session by its parameters, and of an asynchronous one by its own", async () => {
    const s = createSession(book(), { clock: CLOCK })
    const own = (o: object) => Object.fromEntries(Object.entries(o).filter(([, f]) => typeof f === 'function').map(([k, f]) => [k, (f as () => void).length]))
    expect(own(s)).toEqual(SESSION)
    const inline = createInlineCalc()
    const pool = await keptPool()
    for (const calc of [inline, pool]) {
      const a = await calc.createSession(book(), { clock: CLOCK })
      expect({ ...own(a), kill: undefined, historyData: undefined }).toEqual({ ...ASYNC, kill: undefined, historyData: undefined })
      expect(own(calc)).toEqual({ compute: 2, createSession: 2, close: 0 })
      await a.close()
    }
    await inline.close()
    s.close()
  })
})

describe.each(['closures', 'eval'] as const)('arguments a call does not take, execution %s', (execution: Execution) => {
  describe.each(KINDS)('%s', (kind) => {
    const open = async (): Promise<AsyncSession> => (await opener(kind))(book(), { clock: CLOCK, execution })
    const table = kind === 'a synchronous session' ? SESSION : ASYNC

    it("getCells with getViewport's option: refused, saying whose option it is; the session as it was", async () => {
      const s = await open()
      // the call a JavaScript host can make, which the types refuse
      const getCells = s.getCells as (...a: unknown[]) => Promise<object>
      // an asynchronous session's getCells takes a call's options, and refuses the others by their check
      await expect(getCells('S', 'A1:A2', { formulaLocal: true })).rejects.toThrow(table === SESSION ? GETCELLS.message : 'opts: unknown field "formulaLocal"')
      await expect(getCells('S', 'A1:A2', { formulaLocal: true })).rejects.toBeInstanceOf(InputError)
      // undefined, a number or an array past the arguments pass, as map gives them
      expect(await getCells('S', 'A2', undefined)).toEqual({ A2: { value: 42, text: '42', formula: 'A1*21' } })
      if (table === SESSION) expect(await getCells('S', 'A2', 0, [])).toEqual({ A2: { value: 42, text: '42', formula: 'A1*21' } })
      expect([s.revision, (await s.getResult()).sheets[0].cells.A2.value]).toEqual([0, 42])
      await s.close()
    })

    it('every method refuses an options object or a callback past its arguments, by its name', async () => {
      const s = await open()
      for (const [name, max] of Object.entries(table)) {
        if (name === 'registerFunctions') continue
        // subscribing refuses at once, as a synchronous call, in every kind of session (`session-subscribe.test.ts`)
        if (name === 'close' || name === 'subscribe') continue
        const call = (s as unknown as Record<string, (...a: unknown[]) => Promise<unknown>>)[name]
        await expect(call(...Array(max).fill(undefined), { depth: 2 }), name).rejects.toThrow(`${name}: takes ${max} argument${max === 1 ? '' : 's'}, got an object as argument ${max + 1} (depth is an option of explain)`)
        await expect(call(...Array(max).fill(undefined), () => 0), name).rejects.toThrow(InputError)
      }
      await expect((s.close as (...a: unknown[]) => Promise<void>)({ signal: null })).rejects.toThrow('close: takes 0 arguments, got an object as argument 1')
      await s.close()
    })

    it("an unknown option of a session's call is refused with the call that takes it", async () => {
      const s = await open()
      await expect(s.explain('S', 'A2', { formulaLocal: true } as never)).rejects.toThrow('opts: unknown field "formulaLocal" (expected depth, maxNodes, expand, errorDepth) (formulaLocal is an option of getViewport)')
      await expect(s.getViewport('S', 'A1', { depth: 2 } as never)).rejects.toThrow('(depth is an option of explain)')
      // a session's window has the appearance always: the option is the saved window's
      await expect(s.getViewport('S', 'A1', { appearance: true } as never)).rejects.toThrow('(appearance is an option of viewportOf)')
      await expect(s.setCells([{ sheet: 'S', cell: 'A1', input: { value: 3 } }], { formulaLocal: true } as never)).rejects.toThrow('(formulaLocal is an option of getViewport)')
      await expect(s.setCells([{ sheet: 'S', cell: 'A1', input: { value: 3 } }], { clock: CLOCK } as never)).rejects.toThrow('(clock is an option of compute and createSession)')
      await expect(s.setCellText('S', 'A1', '3', { widen: false, maxCells: 2 } as never)).rejects.toThrow('(maxCells is an option of getViewport)')
      await expect(s.pasteText('S', 'A1', '3', { widen: false } as never)).rejects.toThrow('(widen is an option of setCellText, setCellTexts, fillCellText and their previews)')
      await expect(s.setCellText('S', 'A1', '3', { active: 'A1' } as never)).rejects.toThrow('(active is an option of fillCellText and previewFillCellText)')
      expect((await s.explain('S', 'A2', { depth: 1, errorDepth: 2 })).text).toContain('A1*21')
      expect(s.revision).toBe(0)
      await s.close()
    })

    it("a style by its fields where a cell takes its number says where such a style goes", async () => {
      const s = await open()
      await expect(s.setCells([{ sheet: 'S', cell: 'A1', input: { style: { font: { bold: true } } as never } }])).rejects.toThrow("edits[0].input.style: expected the index of a style of the workbook, 0 to 0, got an object (a cell refers to one of the workbook's styles by its index; a session's patchCells takes a style by its fields)")
      expect((await s.patchCells([{ sheet: 'S', cell: 'A1', set: { style: { font: { bold: true } } } }])).changes).toEqual([{ sheet: 'S', cell: 'A1', value: 2, text: '2', style: 0 }])
      await s.close()
    })
  })
})

describe('the functions of the package take no options they do not', () => {
  const ROOT = {
    compute: 2, createSession: 2, createInlineCalc: 1, liveBook: 1, viewportOf: 4, editStructure: 2, copyFormula: 4, validateFormula: 2, validateLocalFormula: 3, validateName: 2, validateNames: 2,
    toLocal: 3, toInvariant: 3, registerLocale: 1, registerRegex: 1, registerPivot: 1, parseEntry: 2, entryText: 2, needsApostrophe: 2, numberFormatSamples: 2, entryWidth: 2, fitColumns: 4, fitRows: 4, displayValue: 2, builtinFormatCode: 2, numberFormatCategory: 2, numberFormatChoices: 1, accountingFormats: 1, errorText: 2,
    scanExternalReferences: 1, formatRefused: 1, linkFileName: 1, linkTarget: 1, isDateFormat: 1, scanReferences: 2, refAt: 3, callAt: 3, validateSheetName: 2, sameValue: 2, canonValue: 1, dateToSerial: 2, serialToDate: 2, debugGeneratedCode: 2, internStyle: 2, columnWidthFromPoints: 1, columnWidthToPoints: 1, escapeColumn: 1, formatClipboard: 2, parseClipboard: 1, functionSignature: 2,
    parseCell: 1, cellAddress: 2, colLetters: 1, colNumber: 1, parseRange: 1, rangeAddress: 1, parseLines: 2, linesKey: 3, patchLines: 3, rectsMeet: 2, rectContains: 2, quoteSheetIfNeeded: 2, nameKey: 1, sameName: 2, outlineGroups: 1, nameAt: 3, columnWidthFromChars: 1, columnWidthToChars: 1, compareValues: 3, findMatcher: 2, findReplacer: 3, mergedArea: 2, valueComparator: 1, outlineEdit: 2, stepDecimals: 4, suggestPivotField: 2, pivotCells: 3, pivotCellAt: 3, renamedValueField: 5, pivotBlankLabel: 1,
  }
  /** Every function the package gives out, by entry point, and the arguments it takes. */
  const FUNCTIONS: [string, Record<string, unknown>, Record<string, number>][] = [
    ['xlcalc', root, ROOT],
    // registerFunctions takes groups, objects, as many as given: its refusal is its own (function-groups.test.ts)
    ['xlcalc/core', core, { ...ROOT, registerFunctions: 0 }],
    // its groups are objects, which registerFunctions takes
    ['xlcalc/functions', groups, {}],
    ['xlcalc/a1', a1, { parseCell: 1, cellAddress: 2, colLetters: 1, colNumber: 1, parseRange: 1, rangeAddress: 1, parseLines: 2, linesKey: 3, patchLines: 3, rectsMeet: 2, rectContains: 2, quoteSheetIfNeeded: 2, nameKey: 1, sameName: 2, outlineGroups: 1, mergedArea: 2, outlineEdit: 2 }],
    ['xlcalc/text', text, { scanExternalReferences: 1, formatRefused: 1, linkFileName: 1, linkTarget: 1, scanReferences: 2, refAt: 3, callAt: 3, nameAt: 3, quoteSheetIfNeeded: 2, columnWidthFromPoints: 1, columnWidthToPoints: 1, columnWidthFromChars: 1, columnWidthToChars: 1, escapeColumn: 1, formatClipboard: 2, parseClipboard: 1, numberFormatCategory: 2, numberFormatChoices: 1, accountingFormats: 1, findMatcher: 2, findReplacer: 3, compareValues: 3, valueComparator: 1, stepDecimals: 4, suggestPivotField: 2, pivotCells: 3, pivotCellAt: 3, renamedValueField: 5, pivotBlankLabel: 1 }],
    ['xlcalc/entry', typedEntry, { parseEntry: 2, entryText: 2, needsApostrophe: 2, numberFormatSamples: 2, isDateFormat: 1 }],
    ['xlcalc/xlsx', xlsx, { readXlsx: 2, writeXlsx: 2, fromLegacy: 2 }],
    ['xlcalc/xlsx/keep', keep, { openKept: 2, writeKept: 3, inspectKept: 2 }],
    ['xlcalc/xls', xls, { readXls: 2 }],
    ['xlcalc/xls/connections', xlsConnections, { readXlsWithConnections: 2 }],
    ['xlcalc/xlsb', xlsb, { readXlsb: 2 }],
    ['xlcalc/xlsx/print', xlsxPrint, {
      readXlsxDrawings: 2, printSheetGeometry: 2, layoutPrintPages: 4, layoutPrintWorkbook: 2,
      printPaperSize: 2, formatPrintHeaderFooter: 2, projectPrintRect: 4, printDrawingBounds: 2, projectPrintDrawings: 4,
    }],
    ['xlcalc/xlsx/charts', xlsxCharts, { readXlsxCharts: 2, resolveChartData: 2 }],
    ['xlcalc/xlsx/drawingml', xlsxDrawingml, { readXlsxDrawingMarkup: 2 }],
    ['xlcalc/xlsx/crypto', xlsxCrypto, { isEncryptedWorkbook: 1, inspectWorkbookEncryption: 2, decryptWorkbook: 2, encryptWorkbook: 2, readEncryptedXlsx: 3, readEncryptedXlsb: 3 }],
    ['xlcalc/agent', agent, { getWorkbookOperations: 0, getWorkbookPatchSchema: 1, inspectWorkbook: 2, searchWorkbook: 3, readWorkbookRange: 2, createWorkbook: 1, previewWorkbookEdit: 3, editWorkbook: 3, verifyWorkbookEdit: 3, openWorkbookSession: 2 }],
    ['xlcalc/csv', csv, { readCsv: 2, writeCsv: 2 }],
    ['xlcalc/locales', locales, { loadLocale: 1 }],
    ['xlcalc/worker', worker, { createCalcPool: 1 }],
    ['xlcalc/function-text', functionText, { functionDescription: 2 }],
    // its levels are objects, which registerRegex takes
    ['xlcalc/regex', regex, {}],
    // its engine is an object, which registerPivot takes
    ['xlcalc/pivot', pivot, {}],
    ['xlcalc/table-styles', tableStyles, { registerTableStyles: 0 }],
  ]

  /** The functions of the print and chart entries that read or write a file, and refuse by a rejected promise. */
  const FILE_CALLS = new Set(['readXlsWithConnections', 'readXlsxDrawings', 'readXlsxCharts', 'readXlsxDrawingMarkup', 'decryptWorkbook', 'encryptWorkbook', 'readEncryptedXlsx', 'readEncryptedXlsb', 'inspectWorkbook', 'searchWorkbook', 'readWorkbookRange', 'createWorkbook', 'previewWorkbookEdit', 'editWorkbook', 'verifyWorkbookEdit', 'openWorkbookSession'])

  for (const [entry, mod, table] of FUNCTIONS)
    it(`${entry}: each function by its parameters, refusing an options object past them`, async () => {
      const fns = Object.fromEntries(Object.entries(mod).filter(([k, f]) => typeof f === 'function' && !/(?:Error|Refusal)$/.test(k)))
      expect(Object.fromEntries(Object.entries(fns).map(([k, f]) => [k, (f as () => void).length]))).toEqual(table)
      for (const [name, max] of Object.entries(table)) {
        if (name === 'registerFunctions') continue
        const f = fns[name] as (...a: unknown[]) => unknown
        const refused = `takes ${max} argument${max === 1 ? '' : 's'}, got an object as argument ${max + 1} (table is an option of toLocal and toInvariant)`
        if ((entry === 'xlcalc/xlsx' && name !== 'fromLegacy') || entry === 'xlcalc/xlsx/keep' || entry === 'xlcalc/xls' || entry === 'xlcalc/xlsb' || entry === 'xlcalc/locales' || FILE_CALLS.has(name)) await expect(f(...Array(max).fill(undefined), { table: 'T' }), name).rejects.toThrow(new InputError(name, refused))
        else expect(() => f(...Array(max).fill(undefined), { table: 'T' }), name).toThrow(new InputError(name, refused))
      }
    })

  it("toLocal, toInvariant and fromLegacy with an unknown option; a callback's index and array pass", () => {
    expect(() => toInvariant('СУММ(A1)', ruRU, { tabel: 'T' } as never)).toThrow('opts: unknown field "tabel" (expected table, externalBooks)')
    expect(() => (toInvariant as (...a: unknown[]) => unknown)('СУММ(A1)', ruRU, { table: 'T' }, { table: 'T' })).toThrow('toInvariant: takes 3 arguments, got an object as argument 4 (table is an option of toLocal and toInvariant)')
    expect(() => toLocal('SUM(A1)', ruRU, { tabel: 'T' } as never)).toThrow('opts: unknown field "tabel" (expected table, externalBooks)')
    expect(() => toLocal('SUM(A1)', ruRU, 'T' as never)).toThrow(InputError)
    expect(toLocal('T[[#This Row],[Qty]]*2', ruRU, { table: 'T' })).toEqual({ ok: true, formula: '[@Qty]*2' })
    expect(() => xlsx.fromLegacy('A1:A2*2', { sheets: 'S' } as never)).toThrow('ctx: unknown field "sheets" (expected names, sheet)')
    expect(xlsx.fromLegacy('A1:A2*2', { sheet: 'S' })).toBe('@A1:A2*2')
    expect(['A1', 'B2'].map(parseCell)).toEqual([{ row: 1, col: 1 }, { row: 2, col: 2 }])
    expect([1, 2].map(root.colLetters)).toEqual(['A', 'B'])
    expect(() => compute(book(), { clock: CLOCK, formulaLocal: true } as never)).toThrow('opts: unknown field "formulaLocal" (expected clock, externals, execution, display, limits, cached, file, unknownFunctions) (formulaLocal is an option of getViewport)')
  })

  it("readXlsx's limits by their fields, and where a stray limits goes", async () => {
    const { data } = await xlsx.writeXlsx({ book: book() })
    await expect(xlsx.readXlsx(data, { limits: { entry: 1 } } as never)).rejects.toThrow('opts.limits: unknown field "entry" (expected entryBytes, totalBytes, ratio)')
    await expect(xlsx.readXlsx(data, { limits: { ratio: 0.5 } })).rejects.toThrow(new InputError('opts.limits.ratio', 'expected a number from 1 to 9007199254740991, got number 0.5'))
    await expect(xlsx.readXlsx(data, { limits: { totalBytes: 0.5 } })).rejects.toThrow(new InputError('opts.limits.totalBytes', 'expected an integer from 1 to 9007199254740991, got number 0.5'))
    expect(() => toLocal('SUM(A1)', ruRU, { limits: {} } as never)).toThrow('(limits is an option of compute, createSession, the calculators and readXlsx)')
    expect((await xlsx.readXlsx(data, { limits: { entryBytes: 1e6, totalBytes: 1e7 } })).book.sheets[0].cells.A2).toEqual({ formula: 'A1*21' })
  })

  it('WorkbookSession methods and xlcalc/agent nested options refuse stray arguments and unknown fields', async () => {
    const created = await agent.createWorkbook({
      clock: CLOCK,
      sheets: [{ name: 'S', cells: { A1: { value: 1 }, A2: { formula: 'A1*2' } } }],
    })
    const ws = await agent.openWorkbookSession(created.data, { clock: CLOCK })
    try {
      const AGENT_SESSION: Record<string, number> = {
        inspect: 1,
        readRange: 1,
        search: 1,
        preview: 2,
        apply: 2,
        undo: 0,
        redo: 0,
        save: 1,
        close: 0,
      }
      const own = (o: object) => Object.fromEntries(Object.entries(o).filter(([, f]) => typeof f === 'function').map(([k, f]) => [k, (f as () => void).length]))
      expect(own(ws)).toEqual(AGENT_SESSION)

      for (const [name, max] of Object.entries(AGENT_SESSION)) {
        const call = (ws as unknown as Record<string, (...a: unknown[]) => unknown>)[name]
        const refused = `takes ${max} argument${max === 1 ? '' : 's'}, got an object as argument ${max + 1} (table is an option of toLocal and toInvariant)`
        if (name === 'save') {
          await expect(call(...Array(max).fill(undefined), { table: 'T' }), name).rejects.toThrow(new InputError(name, refused))
          await expect(call(...Array(max).fill(undefined), () => 0), name).rejects.toBeInstanceOf(InputError)
        } else {
          expect(() => call(...Array(max).fill(undefined), { table: 'T' }), name).toThrow(new InputError(name, refused))
          expect(() => call(...Array(max).fill(undefined), () => 0), name).toThrow(InputError)
        }
      }

      // Unknown option fields on session methods
      expect(() => ws.inspect({ bogus: true } as never)).toThrow(InputError)
      expect(() => ws.readRange({ bogus: true } as never)).toThrow(InputError)
      expect(() => ws.preview([], { bogus: true } as never)).toThrow(InputError)
      expect(() => ws.apply([], { bogus: true } as never)).toThrow(InputError)
      await expect(ws.save({ bogus: true } as never)).rejects.toBeInstanceOf(InputError)
      await expect(ws.save({ encryption: { bogus: true } as never })).rejects.toBeInstanceOf(InputError)
      await expect(ws.save({ encryption: { keyBits: 512 as never } })).rejects.toBeInstanceOf(InputError)
    } finally {
      ws.close()
    }

    // Nested options checked on top-level xlcalc/agent calls even for unencrypted books and recalculate: false
    await expect(agent.inspectWorkbook(created.data, { recalculate: false, limits: { bad: 1 } as never })).rejects.toBeInstanceOf(InputError)
    await expect(agent.inspectWorkbook(created.data, { recalculate: false, cryptoLimits: { bad: 1 } as never })).rejects.toBeInstanceOf(InputError)
    await expect(agent.inspectWorkbook(created.data, { recalculate: false, clock: { now: 'not-a-date', seed: 1 } })).rejects.toBeInstanceOf(InputError)
    await expect(agent.readWorkbookRange(created.data, { recalculate: false, cryptoLimits: { maxSpinCount: -1 } })).rejects.toBeInstanceOf(InputError)
    await expect(agent.createWorkbook({ encryption: { scheme: 'standard' as never } })).rejects.toBeInstanceOf(InputError)
    await expect(agent.editWorkbook(created.data, [], { encryption: { spinCount: -1 } })).rejects.toBeInstanceOf(InputError)
    await expect(agent.verifyWorkbookEdit(created.data, created.data, { cryptoLimits: { maxPackageBytes: 0 } })).rejects.toBeInstanceOf(InputError)
  })
})
