import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { createSession } from '../src/index.js'
import { readXlsxCharts, resolveChartData } from '../src/xlsx-charts.js'
import { readXlsxDrawingMarkup } from '../src/xlsx-drawingml.js'
import { layoutPrintPages, printDrawingBounds, printSheetGeometry, projectPrintDrawings, readXlsxDrawings, readXlsxWithPrint, writeXlsxWithPrint } from '../src/xlsx-print.js'

const kept = (name: string) => readFileSync(new URL('./excel/keep/open/' + name + '.xlsx', import.meta.url))

async function withPart(name: string, path: string, edit: (xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(kept(name))
  const part = zip.file(path)
  if (!part) throw new Error(`Missing fixture part ${path}`)
  zip.file(path, edit(await part.async('string')))
  return zip.generateAsync({ type: 'uint8array' })
}

const xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const drawingml = 'http://schemas.openxmlformats.org/drawingml/2006/main'

function transform(tag: string, x: number, y: number, width: number, height: number): string {
  return `<${tag}><a:off x="${x}" y="${y}"/><a:ext cx="${width}" cy="${height}"/></${tag}>`
}

function group(id: number, contents: string, xfrm = ''): string {
  return `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
    '<xdr:grpSpPr>' + xfrm + '</xdr:grpSpPr>' + contents + '</xdr:grpSp>'
}

function groupTransform(offset: readonly [number, number], extent: readonly [number, number],
  childOffset: readonly [number, number], childExtent: readonly [number, number], orientation = '',
): string {
  return `<a:xfrm${orientation}><a:off x="${offset[0]}" y="${offset[1]}"/><a:ext cx="${extent[0]}" cy="${extent[1]}"/>` +
    `<a:chOff x="${childOffset[0]}" y="${childOffset[1]}"/><a:chExt cx="${childExtent[0]}" cy="${childExtent[1]}"/></a:xfrm>`
}

async function groupedDrawing(file: string, tag: 'graphicFrame' | 'pic', wrap: (child: string) => string): Promise<Uint8Array> {
  return withPart(file, 'xl/drawings/drawing1.xml', xml => {
    const declaration = new RegExp('<xdr:' + tag + '\\b[\\s\\S]*?</xdr:' + tag + '>').exec(xml)?.[0]
    if (!declaration) throw new Error('Missing fixture drawing')
    return `<xdr:wsDr xmlns:xdr="${xdr}" xmlns:a="${drawingml}"><xdr:absoluteAnchor>` +
      '<xdr:pos x="1270000" y="635000"/><xdr:ext cx="2540000" cy="1270000"/>' +
      wrap(declaration) + '<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>'
  })
}

describe('XLSX drawings', () => {
  it('returns an Excel-saved picture, its anchor and lazily read image bytes', async () => {
    const file = await readXlsxDrawings(kept('picture-values'))
    expect(file.issues).toEqual([])
    expect(file.drawings).toContainEqual(expect.objectContaining({
      kind: 'picture', name: 'Picture 2', part: 'xl/media/image1.png', contentType: 'image/png',
      anchor: { kind: 'twoCell', from: { col: 6, row: 15, x: 35, y: 10 }, to: { col: 8, row: 19, x: 9, y: 0 }, editAs: 'oneCell' },
    }))
    const [image, samePart] = await Promise.all([file.readImage('xl/media/image1.png'), file.readImage('XL/MEDIA/IMAGE1.PNG')])
    expect(Array.from(image!.slice(0, 8))).toEqual([137, 80, 78, 71, 13, 10, 26, 10])
    expect(samePart).toBe(image)
    expect(await file.readImage('xl/workbook.xml')).toBeUndefined()
  })

  it('reads a chart inside nested groups and maps its local coordinates to the sheet', async () => {
    const data = await groupedDrawing('chart-values', 'graphicFrame', child => {
      const chart = child.replace(/<xdr:xfrm\b[^>]*(?:\/>|>[\s\S]*?<\/xdr:xfrm>)/, transform('xdr:xfrm', 11000, 7000, 10000, 10000))
      const nested = group(9001, chart, groupTransform([60000, 45000], [100000, 50000], [1000, 2000], [40000, 20000]))
      return group(9000, nested, groupTransform([0, 0], [200000, 100000], [10000, 20000], [200000, 100000]))
    })
    const [drawings, charts] = await Promise.all([readXlsxDrawings(data), readXlsxCharts(data)])
    expect(drawings.issues).toEqual([])
    expect(charts.issues).toEqual([])
    expect(charts.charts).toHaveLength(1)
    const outer = drawings.drawings[0]
    if (outer?.kind !== 'group') throw new Error('Missing group')
    const inner = outer.children[0]
    if (inner?.kind !== 'group') throw new Error('Missing inner group')
    const chart = charts.charts[0]
    expect(inner.children).toEqual([chart.frame])
    expect(chart.groups[0].series[0].values?.points[0].value).toBe(200)
    expect(printDrawingBounds(chart.frame.anchor, printSheetGeometry({}))).toEqual({ x: 175, y: 87.5, width: 25, height: 25 })
  })

  it('loads a grouped picture and applies its parent rotation and flip to the bounds', async () => {
    const data = await groupedDrawing('picture-values', 'pic', child => {
      const picture = child.replace(/<a:xfrm\b[^>]*(?:\/>|>[\s\S]*?<\/a:xfrm>)/, transform('a:xfrm', 20000, 20000, 50000, 30000))
      return group(9000, picture, groupTransform([0, 0], [200000, 100000], [0, 0], [200000, 100000], ' rot="5400000" flipH="1"'))
    })
    const { drawings, issues, readImage } = await readXlsxDrawings(data)
    expect(issues).toEqual([])
    const parent = drawings[0]
    if (parent?.kind !== 'group') throw new Error('Missing group')
    const picture = parent.children[0]
    if (picture?.kind !== 'picture') throw new Error('Missing grouped picture')
    expect(picture.contentType).toBe('image/png')
    const image = await readImage(picture.part)
    expect(Array.from(image!.slice(0, 8))).toEqual([137, 80, 78, 71, 13, 10, 26, 10])
    const bounds = printDrawingBounds(picture.anchor, printSheetGeometry({}))
    expect(bounds?.x).toBeCloseTo(200)
    expect(bounds?.y).toBeCloseTo(130)
    expect(bounds?.width).toBeCloseTo(30)
    expect(bounds?.height).toBeCloseTo(50)
  })

  it('rotates a group member before applying nonuniform parent scaling', async () => {
    const data = await groupedDrawing('picture-values', 'pic', child => {
      const xfrm = transform('a:xfrm', 30000, 30000, 20000, 20000).replace('<a:xfrm>', '<a:xfrm rot="5400000">')
      const picture = child.replace(/<a:xfrm\b[^>]*(?:\/>|>[\s\S]*?<\/a:xfrm>)/, xfrm)
      return group(9000, picture, groupTransform([0, 0], [200000, 100000], [0, 0], [100000, 100000]))
    })
    const { drawings } = await readXlsxDrawings(data)
    const parent = drawings[0]
    if (parent?.kind !== 'group') throw new Error('Missing group')
    const geometry = printSheetGeometry({}, { usedRange: 'A1:Z40' })
    const { pages } = layoutPrintPages({ sheet: parent.sheet, areas: ['A1:Z40'] }, geometry, { width: 800, height: 600 })
    const [projection] = projectPrintDrawings(parent.children, pages[0], geometry)
    expect(projection.regions[0].source.width).toBeCloseTo(40)
    expect(projection.regions[0].source.height).toBeCloseTo(20)
  })

  it('retains a chart inside a group without inventing missing coordinates', async () => {
    const data = await groupedDrawing('chart-values', 'graphicFrame', child => group(9000, child))
    const { charts, issues } = await readXlsxCharts(data)
    expect(issues).toEqual([])
    expect(charts).toHaveLength(1)
    expect(charts[0].frame.anchor.kind).toBe('groupChild')
    expect(printDrawingBounds(charts[0].frame.anchor, printSheetGeometry({}))).toBeUndefined()
  })

  it('keeps spreadsheet shapes, groups, connectors and linked content at their source ranges', async () => {
    const xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
    const a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const from = '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff>' +
      '<xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
    const anchor = (content: string, printable = true) => '<xdr:oneCellAnchor>' + from +
      '<xdr:ext cx="127000" cy="254000"/>' + content + `<xdr:clientData fPrintsWithSheet="${Number(printable)}"/></xdr:oneCellAnchor>`
    const shape = '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="Shape"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="123456"/></a:fgClr></a:pattFill></xdr:spPr></xdr:sp>'
    const group = '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>' +
      '<xdr:grpSpPr/>' + shape + '</xdr:grpSp>'
    const connector = '<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Line"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>' +
      '<xdr:spPr><a:xfrm rot="5400000"/><a:prstGeom prst="line"><a:avLst/></a:prstGeom>' +
      '<a:ln w="25400"><a:prstDash val="dash"/><a:tailEnd type="arrow"/></a:ln></xdr:spPr></xdr:cxnSp>'
    const graphic = '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="Diagram"/><xdr:cNvGraphicFramePr/>' +
      '</xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="urn:test:diagram"/></a:graphic></xdr:graphicFrame>'
    const content = '<xdr:contentPart r:id="embedded"/>'
    const xml = `<xdr:wsDr xmlns:xdr="${xdr}" xmlns:a="${a}" xmlns:r="${rel}">` +
      [anchor(shape), anchor(group), anchor(connector, false), anchor(graphic), anchor(content)].join('') + '</xdr:wsDr>'
    const bytes = await withPart('picture-values', 'xl/drawings/drawing1.xml', () => xml)
    const [{ drawings, issues }, markup, charts] = await Promise.all([
      readXlsxDrawings(bytes), readXlsxDrawingMarkup(bytes), readXlsxCharts(bytes),
    ])
    expect(issues).toEqual([])
    expect(charts).toEqual({ charts: [], issues: [] })
    const fill = { kind: 'pattern', preset: 'pct50', foreground: { kind: 'srgbClr', value: '123456' } }
    expect(drawings).toMatchObject([
      { kind: 'shape', name: 'Shape', appearance: { fills: [fill] } },
      { kind: 'group', name: 'Group', children: [{ appearance: { fills: [fill] } }] },
      { kind: 'connector', name: 'Line', rotation: 90, printable: false, appearance: {
        lines: [{ width: '25400', dashes: [{ kind: 'preset', value: 'dash' }], ends: [{ end: 'tail', kind: 'arrow' }] }],
      } },
      { kind: 'graphicFrame', name: 'Diagram', graphicDataUri: 'urn:test:diagram' },
      { kind: 'contentPart', relationshipId: 'embedded' },
    ])
    const drawingPart = markup.parts.find(part => part.name === 'xl/drawings/drawing1.xml')!
    for (const [index, declaration] of [shape, group, connector, graphic, content].entries()) {
      const object = drawings[index]
      if (!('source' in object)) throw new Error('Missing drawing source')
      expect(object.source.part).toBe(drawingPart.name)
      expect(drawingPart.text.slice(object.source.start, object.source.end)).toBe(declaration)
    }
  })

  it.each([[0, 0], [152400, 12]])('reads a stored zero picture height with transform extent %s', async (height, expectedHeight) => {
    const bytes = await withPart('picture-values', 'xl/drawings/drawing1.xml', xml => xml
      .replace('<xdr:twoCellAnchor editAs="oneCell">', '<xdr:oneCellAnchor>')
      .replace('</xdr:twoCellAnchor>', '</xdr:oneCellAnchor>')
      .replace(/<xdr:to>[\s\S]*?<\/xdr:to>/, '<xdr:ext cx="127000" cy="0"/>')
      .replace(/<a:ext cx="[0-9]+" cy="[0-9]+"\/>/, `<a:ext cx="254000" cy="${height}"/>`))
    const { issues, drawings: [picture] } = await readXlsxDrawings(bytes)
    expect(issues).toEqual([])
    expect(picture).toMatchObject({ kind: 'picture', anchor: { kind: 'oneCell', size: { width: 10, height: expectedHeight } } })
    const bounds = printDrawingBounds(picture.anchor, printSheetGeometry({}))
    expect(bounds?.height).toBe(expectedHeight || undefined)
  })

  it('reads a VML note without a cell anchor using the absolute coordinates saved in its style', async () => {
    const created = await writeXlsxWithPrint({ book: { sheets: [{ name: 'S', cells: { A2: { note: { text: 'note' } } } }] } }, [])
    const zip = await JSZip.loadAsync(created.data)
    const part = zip.file(/\.vml$/)[0]
    const xml = (await part.async('string'))
      .replace(/<x:Anchor>[^<]*<\/x:Anchor>/, '')
      .replace(/margin-left:[^;]+;margin-top:[^;]+;width:[^;]+;height:[^;]+;/,
        'margin-left:27.5pt;margin-top:4.5pt;width:96px;height:60px;')
    zip.file(part.name, xml)
    const { issues, drawings } = await readXlsxDrawings(await zip.generateAsync({ type: 'uint8array' }))
    expect(issues).toEqual([])
    expect(drawings).toMatchObject([{ kind: 'note', cell: 'A2', hidden: true,
      anchor: { kind: 'absolute', bounds: { x: 27.5, y: 4.5, width: 72, height: 45 } },
    }])
  })

  it.each([
    ['picture-values', ['E14:E20', 'F14:F20', 'G14:G20', 'H14:H20', 'I14:I20'], [0, 1, 1, 1, 0]],
    ['chart-values', ['E1:G5', 'H1:M5', 'N1:P5'], [1, 1, 0]],
  ] as const)('assigns %s objects to the pages where Windows Excel printed them', async (name, areas, expected) => {
    const data = kept(name)
    const [{ book, sheetDefaults }, { drawings }] = await Promise.all([readXlsxWithPrint(data), readXlsxDrawings(data)])
    const dataSheet = book.sheets.find((sheet) => sheet.name === 'Data')!
    const geometry = printSheetGeometry(dataSheet, { ...sheetDefaults.find((entry) => entry.sheet === dataSheet.name), font: book.font })
    const target = { width: 841.92, height: 595.32 }
    const { pages } = layoutPrintPages({ sheet: dataSheet.name, areas }, geometry, target)
    const objects = drawings.filter((drawing) => drawing.sheet === dataSheet.name)
    const placed = pages.map((page) => projectPrintDrawings(objects, page, geometry))
    expect(placed.map((list) => list.length)).toEqual(expected)
    for (const drawing of placed.flat()) {
      expect(drawing.regions[0].source.width).toBeLessThan(drawing.bounds.width)
    }
  })

  it('places a shown legacy note where its box intersects the page, even when its cell is outside', async () => {
    const settings = {
      sheet: 'S', areas: ['A1:A4', 'B1:B4', 'C1:C4'],
      setup: { cellComments: 'asDisplayed' as const },
    }
    const { data } = await writeXlsxWithPrint({ book: { sheets: [{ name: 'S', cells: {
      A2: { note: { text: 'On the neighboring page', shown: true } },
      B2: { note: { text: 'Hidden' } },
    } }] } }, [settings])
    const { drawings, issues } = await readXlsxDrawings(data)
    expect(issues).toEqual([])
    expect(drawings.map((drawing) => drawing.kind === 'note' && [drawing.cell, drawing.hidden])).toEqual([['A2', false], ['B2', true]])
    const geometry = printSheetGeometry({}, { usedRange: 'A1:C4' })
    const pages = layoutPrintPages(settings, geometry, { width: 400, height: 260 }).pages
    expect(pages.map((page) => projectPrintDrawings(drawings, page, geometry, { setup: settings.setup }).map((drawing) => drawing.drawing.id)))
      .toEqual([[], [drawings[0].id], [drawings[0].id]])
    const last = projectPrintDrawings(drawings, pages[2], geometry, { setup: settings.setup })[0]
    expect(last.regions[0].target.x).toBeLessThan(pages[2].body.x)
    expect(last.regions[0].target.width).toBe(last.bounds.width)
    expect(projectPrintDrawings(drawings, pages[1], geometry)).toEqual([])
  })

  it('reads saved types, axis ids, labels and caches, and updates the series through a session', async () => {
    const data = kept('chart-values')
    const [{ charts, issues }, { book }, { drawings }] = await Promise.all([
      readXlsxCharts(data), readXlsxWithPrint(data), readXlsxDrawings(data),
    ])
    expect(issues).toEqual([])
    expect(charts).toHaveLength(1)
    const [chart] = charts
    expect(chart.frame).toMatchObject({ kind: 'chart', part: 'xl/charts/chart1.xml' })
    expect(drawings).toContainEqual(chart.frame)
    const [group] = chart.groups
    expect(group).toMatchObject({ type: 'bar', direction: 'col', grouping: 'clustered' })
    expect(group.axes).toEqual(chart.axes.map((axis) => axis.id))
    expect(group.series[0].categories?.points[0]).toEqual({ index: 0, value: 'East' })
    expect(group.series[0].values?.points[0]).toEqual({ index: 0, value: 200 })
    const session = createSession(book)
    session.setCells([{ sheet: 'Data', cell: 'B2', input: { value: 123 } }])
    const updated = resolveChartData(chart, session)
    expect(updated.groups[0].series[0].values?.points[0]).toEqual({ index: 0, value: 123 })
    expect(group.series[0].values?.points[0]).toEqual({ index: 0, value: 200 })
  })

  it('uses the Strict chart namespace even when another namespace shadows local names', async () => {
    const data = await withPart('chart-values', 'xl/charts/chart1.xml', xml => xml
      .replaceAll('http://schemas.openxmlformats.org/drawingml/2006/chart', 'http://purl.oclc.org/ooxml/drawingml/chart')
      .replaceAll('xmlns:c=', 'xmlns:plot=')
      .replaceAll('<c:', '<plot:').replaceAll('</c:', '</plot:')
      .replace('<plot:cat>', '<foreign:cat xmlns:foreign="urn:foreign"><foreign:v>wrong</foreign:v></foreign:cat><plot:cat>'))
    const { charts, issues } = await readXlsxCharts(data)
    expect(issues).toEqual([])
    expect(charts[0].groups[0].series[0].categories?.points[0]).toEqual({ index: 0, value: 'East' })
  })

  it('reads Strict picture geometry and relationships by namespace', async () => {
    const data = await withPart('picture-values', 'xl/drawings/drawing1.xml', xml => xml
      .replaceAll('http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main')
      .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships')
      .replaceAll('xmlns:a=', 'xmlns:pic=')
      .replaceAll('<a:', '<pic:').replaceAll('</a:', '</pic:')
      .replace('r:embed="rId1"', 'foreign:embed="wrong" xmlns:foreign="urn:foreign" r:embed="rId1"')
      .replace('<pic:stretch>', '<pic:srcRect l="12000" b="-3%"/><pic:stretch>')
      .replace('<pic:xfrm>', '<pic:xfrm rot="5400000" flipH="1">'))
    const { drawings, issues } = await readXlsxDrawings(data)
    expect(issues).toEqual([])
    expect(drawings[0]).toMatchObject({
      kind: 'picture', rotation: 90, flipX: true, crop: { left: 0.12, top: 0, right: 0, bottom: -0.03 },
    })
  })

  it('accepts a host resolver for a named source and retains its file cache when unresolved', async () => {
    const { charts: [chart] } = await readXlsxCharts(kept('chart-values'))
    const [series] = chart.groups[0].series
    series.values = { ...series.values!, reference: 'book.xlsx!DynamicValues' }
    const reader = { getValues: () => [['other']], resolve: (reference: string) => reference.endsWith('!DynamicValues') ? [7, null, 9] : undefined }
    const resolved = resolveChartData(chart, reader).groups[0].series[0]
    expect(resolved.values?.points).toEqual([{ index: 0, value: 7 }, { index: 1, value: null }, { index: 2, value: 9 }])
    expect(resolveChartData(chart, { getValues: reader.getValues }).groups[0].series[0].values).toBe(series.values)
  })

  it('can read a line chart from a dedicated chart sheet', async () => {
    const { charts, issues } = await readXlsxCharts(kept('chartsheet-values'))
    expect(issues).toEqual([])
    expect(charts[0].frame).toMatchObject({ sheet: 'Trend', sheetKind: 'chartsheet', anchor: { kind: 'absolute' } })
    expect(charts[0].groups[0].type).toBe('line')
  })
})
