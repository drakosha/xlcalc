import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { readXlsxCharts, resolveChartData } from '../src/xlsx-charts.js'
import { readXlsxDrawingMarkup, type MarkupElement, type XlsxMarkupSource } from '../src/xlsx-drawingml.js'
import { readXlsxDrawings } from '../src/xlsx-print.js'

const CHART_PART = 'xl/charts/chart1.xml'
const DRAWING_PART = 'xl/drawings/drawing1.xml'
const DRAWING_RELS = 'xl/drawings/_rels/drawing1.xml.rels'
const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const CHART_EX = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
const CHART_EX_2015 = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'

async function chartFile(chart: string, extended?: string, choiceNamespace?: string): Promise<Uint8Array> {
  const data = readFileSync(new URL('./excel/keep/open/chart-values.xlsx', import.meta.url))
  const zip = await JSZip.loadAsync(data)
  zip.file(CHART_PART, chart)
  if (extended !== undefined) {
    const drawing = await zip.file(DRAWING_PART)!.async('string')
    const relationships = await zip.file(DRAWING_RELS)!.async('string')
    const reference = /<c:chart [^>]*\/>/
    const chartEx = '<cx:chart r:id="chartEx"/>'
    const alternate = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:cx="${CHART_EX}" xmlns:r="${REL}"`
    const content = choiceNamespace === undefined
      ? drawing.replace(reference, original => alternate +
        `><mc:Choice Requires="cx">${chartEx}</mc:Choice><mc:Fallback>${original}</mc:Fallback></mc:AlternateContent>`)
      : drawing.replace(/<xdr:graphicFrame\b[\s\S]*?<\/xdr:graphicFrame>/, frame => alternate +
        ` xmlns:required="${choiceNamespace}"><mc:Choice Requires="required">${frame.replace(reference, chartEx)}</mc:Choice>` +
        `<mc:Fallback>${frame}</mc:Fallback></mc:AlternateContent>`)
    zip.file(DRAWING_PART, content)
    zip.file(DRAWING_RELS, relationships.replace('</Relationships>',
      '<Relationship Id="chartEx" Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="../charts/chartEx1.xml"/></Relationships>'))
    zip.file('xl/charts/chartEx1.xml', extended)
  }
  return zip.generateAsync({ type: 'uint8array' })
}

it('projects every classic chart family and resolves bubble size against the workbook', async () => {
  const chartGroups = [
    'area', 'area3D', 'bar', 'bar3D', 'bubble', 'doughnut', 'line', 'line3D', 'ofPie', 'pie', 'pie3D',
    'radar', 'scatter', 'stock', 'surface', 'surface3D',
  ]
  const bubble = '<c:bubbleSize><c:numRef><c:f>Data!$B$2</c:f><c:numCache><c:ptCount val="1"/>' +
    '<c:pt idx="0"><c:v>200</c:v></c:pt></c:numCache></c:numRef></c:bubbleSize>'
  const groups = chartGroups.map(kind => `<c:${kind}Chart><c:ser><c:idx val="0"/><c:order val="0"/>` +
    (kind === 'bubble' ? bubble : '') + `</c:ser></c:${kind}Chart>`).join('')
  const data = await chartFile(`<c:chartSpace xmlns:c="${CHART}"><c:chart><c:plotArea>${groups}</c:plotArea></c:chart></c:chartSpace>`)
  const { charts: [chart], issues } = await readXlsxCharts(data)
  expect(issues).toEqual([])
  expect(chart.groups.map(group => group.type)).toEqual(chartGroups)
  const saved = chart.groups[4].series[0]
  expect(saved.size?.points).toEqual([{ index: 0, value: 200 }])
  const live = resolveChartData(chart, { getValues: () => [[123]] })
  expect(live.groups[4].series[0].size?.points).toEqual([{ index: 0, value: 123 }])
  expect(saved.size?.points[0].value).toBe(200)
})

it('selects a ChartEx frame over its classic fallback and joins series to dimensions and axes', async () => {
  const classic = `<c:chartSpace xmlns:c="${CHART}"><c:chart><c:plotArea><c:barChart/></c:plotArea></c:chart></c:chartSpace>`
  const extended = `<cx:chartSpace xmlns:cx="${CHART_EX}"><cx:chartData><cx:data id="2">` +
    '<cx:strDim type="cat"><cx:lvl ptCount="4"><cx:pt idx="1">North</cx:pt></cx:lvl></cx:strDim>' +
    '<cx:numDim type="val"><cx:f>Data!$B$2</cx:f><cx:lvl ptCount="4" formatCode="0.00"><cx:pt idx="1">-3E2</cx:pt></cx:lvl></cx:numDim>' +
    '</cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall">' +
    '<cx:dataId val="2"/><cx:axisId>6</cx:axisId></cx:series></cx:plotAreaRegion>' +
    '<cx:axis id="6"><cx:valScaling min="-400" max="3"/></cx:axis></cx:plotArea></cx:chart></cx:chartSpace>'
  const data = await chartFile(classic, extended)
  const [{ charts: [chart], issues }, { drawings }] = await Promise.all([readXlsxCharts(data), readXlsxDrawings(data)])
  expect(issues).toEqual([])
  expect(chart.frame).toMatchObject({ id: drawings[0].id, part: 'xl/charts/chartEx1.xml' })
  expect(chart.groups).toMatchObject([{ type: 'waterfall', axes: ['6'], series: [{
    categories: { points: [{ index: 1, value: 'North' }], count: 4 },
    values: { reference: 'Data!$B$2', points: [{ index: 1, value: -300 }], count: 4, format: '0.00' },
  }] }])
  expect(chart.axes).toMatchObject([{ kind: 'value', id: '6', min: -400, max: 3 }])
  const live = resolveChartData(chart, { getValues: () => [[123]] })
  expect(live.groups[0].series[0].values?.points).toEqual([{ index: 0, value: 123 }])
})

it.each([
  [CHART_EX_2015, 'xl/charts/chartEx1.xml', 'waterfall'],
  ['urn:fixture:unsupported-chartex', CHART_PART, 'bar'],
])('selects the correct anchor branch for the namespace %s', async (namespace, expectedPart, expectedType) => {
  const classic = `<c:chartSpace xmlns:c="${CHART}"><c:chart><c:plotArea><c:barChart/></c:plotArea></c:chart></c:chartSpace>`
  const extended = `<cx:chartSpace xmlns:cx="${CHART_EX}"><cx:chart><cx:plotArea><cx:plotAreaRegion>` +
    '<cx:series layoutId="waterfall"/></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>'
  const data = await chartFile(classic, extended, namespace)
  const [{ charts, issues }, { drawings }] = await Promise.all([readXlsxCharts(data), readXlsxDrawings(data)])
  expect(issues).toEqual([])
  expect(charts).toHaveLength(1)
  expect(charts[0].frame.part).toBe(expectedPart)
  expect(charts[0].frame).toEqual(drawings[0])
  expect(charts[0].groups[0].type).toBe(expectedType)
})

function find(node: MarkupElement<XlsxMarkupSource>, local: string): MarkupElement<XlsxMarkupSource> {
  const child = node.content.find(item => typeof item !== 'string' && item.local === local)
  if (!child || typeof child === 'string') throw new Error(`Missing ${local}`)
  return child
}

it('exposes schema declarations for linked chart parts and DrawingML shapes ignored by the print projection', async () => {
  const chart = `<c:chartSpace xmlns:c="${CHART}"><c:chart><c:plotArea><c:layout><c:manualLayout>` +
    '<c:w val="0.75"/></c:manualLayout></c:layout><c:barChart/></c:plotArea></c:chart></c:chartSpace>'
  const zip = await JSZip.loadAsync(await chartFile(chart))
  const drawing = await zip.file(DRAWING_PART)!.async('string')
  const shape = '<xdr:absoluteAnchor><xdr:pos x="3" y="4"/><xdr:ext cx="5" cy="6"/>' +
    '<xdr:sp><xdr:spPr><a:gradFill><a:gsLst><a:gs pos="100000"><a:srgbClr val="112233"/></a:gs></a:gsLst>' +
    '</a:gradFill></xdr:spPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>'
  zip.file(DRAWING_PART, drawing.replace('</xdr:wsDr>', shape + '</xdr:wsDr>'))
  const { parts, issues } = await readXlsxDrawingMarkup(await zip.generateAsync({ type: 'uint8array' }))
  expect(issues).toEqual([])
  const drawingPart = parts.find(part => part.name === DRAWING_PART)!
  const gradient = find(find(find(find(drawingPart.root, 'absoluteAnchor'), 'sp'), 'spPr'), 'gradFill')
  expect(gradient.schemaType?.local).toBe('CT_GradientFillProperties')
  expect(drawingPart.relationships).toContainEqual(expect.objectContaining({ kind: 'chart', target: CHART_PART }))
  const chartPart = parts.find(part => part.name === CHART_PART)!
  const plot = find(find(chartPart.root, 'chart'), 'plotArea')
  const width = find(find(find(plot, 'layout'), 'manualLayout'), 'w')
  expect(width.attributes[0]).toMatchObject({ local: 'val', value: 0.75 })
  expect(chartPart.text.slice(width.source.start, width.source.end)).toBe('<c:w val="0.75"/>')
})

it('reads a dashboard-only ChartEx with saved data bindings and inline and linked artifacts', async () => {
  const classic = `<c:chartSpace xmlns:c="${CHART}"><c:chart><c:plotArea><c:barChart/></c:plotArea></c:chart></c:chartSpace>`
  const extended = `<cx:chartSpace xmlns:cx="${CHART_EX}" version="1.1"><cx:chartData><cx:data id="2">` +
    '<cx:strDim type="cat"><cx:lvl ptCount="2"><cx:pt idx="0">North</cx:pt></cx:lvl></cx:strDim>' +
    '<cx:numDim type="val"><cx:f>Data!$B$2</cx:f><cx:lvl ptCount="2"><cx:pt idx="1">200</cx:pt></cx:lvl></cx:numDim>' +
    '</cx:data></cx:chartData><cx:dashboard entrypoint="report"><cx:bindings>' +
    '<cx:binding name="amount" id="2" type="val"/></cx:bindings><cx:artifacts>' +
    '<cx:artifact name="report" type="html">&lt;p&gt;Report _x0041_&lt;/p&gt;</cx:artifact>' +
    '<cx:artifact name="appendix" type="html" source="rId7"/></cx:artifacts></cx:dashboard></cx:chartSpace>'

  const data = await chartFile(classic, extended)
  const [{ charts: [chart], issues }, { drawings }] = await Promise.all([readXlsxCharts(data), readXlsxDrawings(data)])
  expect(issues).toEqual([])
  expect(chart.frame.id).toBe(drawings[0].id)
  expect(chart.groups).toEqual([])
  expect(chart).toMatchObject({
    dashboards: [{
      entrypoint: 'report',
      bindings: [{ name: 'amount', dataId: 2, dimensionType: 'val', data: { reference: 'Data!$B$2', points: [{ index: 1, value: 200 }] } }],
      artifacts: [
        { name: 'report', type: 'html', content: '<p>Report _x0041_</p>' },
        { name: 'appendix', type: 'html', relationshipId: 'rId7', content: '' },
      ],
    }],
  })
  const resolved = resolveChartData(chart, { getValues: () => [[123]] })
  expect(resolved.dashboards?.[0].bindings[0].data?.points).toEqual([{ index: 0, value: 123 }])
  expect(chart.dashboards?.[0].bindings[0].data?.points).toEqual([{ index: 1, value: 200 }])
})

it('exposes manual plot layout, 3D view and legend overrides on the public chart', async () => {
  const chart = `<c:chartSpace xmlns:c="${CHART}"><c:chart><c:title><c:layout/></c:title>` +
    '<c:view3D><c:rotX val="-20"/><c:hPercent val="125%"/><c:rotY/><c:depthPercent val="180"/><c:rAngAx val="0"/>' +
    '</c:view3D><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:wMode val="edge"/>' +
    '<c:x val="0"/><c:w val="0.75"/></c:manualLayout></c:layout><c:bar3DChart/>' +
    '<c:dTable><c:showKeys/></c:dTable></c:plotArea><c:legend><c:legendPos/>' +
    '<c:legendEntry><c:idx val="1"/><c:delete/></c:legendEntry><c:overlay/></c:legend></c:chart></c:chartSpace>'
  const { charts: [model], issues } = await readXlsxCharts(await chartFile(chart))
  expect(issues).toEqual([])
  expect(model.presentation).toMatchObject({
    title: { layout: {} }, view3D: { rotationX: -20, rotationY: 0, heightPercent: 125, depthPercent: 180, rightAngleAxes: false },
    plotAreas: [{ layout: { manual: { target: 'inner', widthMode: 'edge', x: 0, width: 0.75 } }, dataTable: { legendKeys: true } }],
    legend: { position: 'r', overlay: true, entries: [{ index: 1, deleted: true }] },
  })
  expect(model.legend).toEqual({ position: 'r', overlay: true })
})
