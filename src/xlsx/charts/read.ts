/** ChartML types, axes, styles, and data references with their saved caches. */
import { classicPlotSources, isChartNamespace, readClassicChart, type PlotDataRole } from '@oxset/ooxml/chartml'
import type { ChartAxis as ParsedAxis, ChartGroupKind, ChartGroup as ParsedGroup, ChartSeries as ParsedSeries, ChartText } from '@oxset/ooxml/chartml'
import { isDrawingNamespace, readSolidFill, rgbHex } from '@oxset/ooxml/drawingml'
import { xmlNumber } from '../drawings/anchors.js'
import { drawingParts, drawingTheme, openDrawingPackage } from '../drawings/package.js'
import { chartFrames } from '../drawings/read.js'
import type { ChartDrawing, DrawingReadIssue } from '../drawings/types.js'
import { drawingXml, type DrawingXml, type DrawingXmlNode } from '../drawings/xml.js'
import { palette } from '../styles/color.js'
import type { ReadXlsxOptions } from '../types.js'
import { flag } from '../xml/scan.js'
import { projectExtendedChart } from './extended.js'
import { projectPlotSource, type Located } from './saved-data.js'
import type { ChartAxis, ChartGroup, ChartSeries, ChartSource, ChartStyle, ClassicChartFamily, XlsxChart, XlsxCharts } from './types.js'

const GROUP: Readonly<Record<ChartGroupKind, ClassicChartFamily>> = {
  areaChart: 'area', area3DChart: 'area3D', barChart: 'bar', bar3DChart: 'bar3D',
  bubbleChart: 'bubble', doughnutChart: 'doughnut', lineChart: 'line', line3DChart: 'line3D',
  ofPieChart: 'ofPie', pieChart: 'pie', pie3DChart: 'pie3D', radarChart: 'radar', scatterChart: 'scatter',
  stockChart: 'stock', surfaceChart: 'surface', surface3DChart: 'surface3D',
}

const AXIS: Readonly<Record<string, ChartAxis['kind']>> = {
  catAx: 'category', dateAx: 'date', valAx: 'value', serAx: 'series',
}

function titleSource(title: ChartText<Located> | undefined): ChartSource | undefined {
  if (title) return projectPlotSource(classicPlotSources(title.data), 'name', title.paragraphs.join(''))
}

const THEME_COLORS = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']

function color(xml: DrawingXml, node: DrawingXmlNode, theme: string[]): string | undefined {
  const fill = readSolidFill(xml, node)
  if (fill?.kind === 'none') return 'none'
  const color = fill?.color
  const value = color?.kind === 'srgbClr' ? color.value
    : color?.kind === 'schemeClr' ? theme[THEME_COLORS.indexOf(color.value ?? '')] : undefined
  const hex = rgbHex(value)
  if (hex) return '#' + hex
}

function style(xml: DrawingXml, node: DrawingXmlNode | undefined, theme: string[]): ChartStyle | undefined {
  if (!node) return
  const fill = color(xml, node, theme)
  const line = xml.children(node).find(child => child.local === 'ln' && isDrawingNamespace(child.ns))
  const stroke = line && color(xml, line, theme)
  const width = line && xmlNumber(line.attributes.w)
  if (fill || stroke || width !== undefined) return {
    ...(fill ? { fill } : {}), ...(stroke ? { stroke } : {}), ...(width === undefined ? {} : { strokeWidth: width / 12700 }),
  }
}

function richText(xml: DrawingXml, rich: DrawingXmlNode): string[] {
  return xml.children(rich).filter(node => node.local === 'p' && isDrawingNamespace(node.ns)).map(paragraph =>
    xml.children(paragraph).filter(run => (run.local === 'r' || run.local === 'fld') && isDrawingNamespace(run.ns))
      .flatMap(run => xml.children(run)).filter(node => node.local === 't' && isDrawingNamespace(node.ns))
      .map(node => xml.text(node) ?? '').join(''))
}

function chart(source: string, frame: ChartDrawing, theme: string[], issues: DrawingReadIssue[]): XlsxChart | undefined {
  const report = () => issues.push({ sheet: frame.sheet, part: frame.part, reason: 'unsupportedChart' })
  const xml = drawingXml(source)
  if (!xml) {
    report()
    return
  }
  const chartChildren = (node: DrawingXmlNode) => xml.children(node).filter(child => isChartNamespace(child.ns))
  const childOf = (node: DrawingXmlNode, name: string) => chartChildren(node).find(child => child.local === name)
  const val = (node: DrawingXmlNode, name: string) => childOf(node, name)?.attributes.val
  const context = { xml, locate: (node: DrawingXmlNode) => ({ xml: node }), richText: (node: DrawingXmlNode) => richText(xml, node) }
  const extended = projectExtendedChart(frame, context, node => style(xml, node, theme))
  if (extended) return extended
  const parsed = readClassicChart(xml.root, context)
  const model = parsed?.charts[0]
  const plot = model?.plotAreas[0]
  if (!model || !plot) {
    report()
    return
  }

  const projectSeries = (item: ParsedSeries<Located>): ChartSeries => {
    const inputs = classicPlotSources(item.data)
    const data = (role: PlotDataRole) => projectPlotSource(inputs, role)
    const marker = childOf(item.xml, 'marker')
    const size = data('size')
    const errorPlus = data('errorPlus')
    const errorMinus = data('errorMinus')
    return {
      name: data('name'),
      categories: data('categories'),
      values: data('values'),
      x: data('x'),
      y: data('y'),
      ...(size && { size }),
      ...(errorPlus && { errorPlus }),
      ...(errorMinus && { errorMinus }),
      style: style(xml, childOf(item.xml, 'spPr'), theme),
      ...(marker && marker.end !== marker.open ? { marker: { symbol: val(marker, 'symbol'), size: xmlNumber(val(marker, 'size')) } } : {}),
    }
  }
  const projectGroup = (item: ParsedGroup<Located>, type: ChartGroup['type']): ChartGroup => {
    const ordered = item.series.map((series, index) => ({ series, order: series.order ?? xmlNumber(val(series.xml, 'order')) ?? index }))
    ordered.sort((a, b) => a.order - b.order)
    const radarStyle = val(item.xml, 'radarStyle')
    const ofPieType = val(item.xml, 'ofPieType')
    return {
      type, axes: chartChildren(item.xml).flatMap(node => node.local === 'axId' && node.attributes.val ? [node.attributes.val] : []),
      series: ordered.map(entry => projectSeries(entry.series)),
      direction: item.direction, grouping: item.grouping, scatterStyle: val(item.xml, 'scatterStyle'),
      ...(radarStyle !== undefined && { radarStyle }),
      ...(ofPieType !== undefined && { ofPieType }),
      gapWidth: xmlNumber(val(item.xml, 'gapWidth')), holeSize: xmlNumber(val(item.xml, 'holeSize')),
    }
  }
  const projectAxis = (item: ParsedAxis<Located>): ChartAxis | undefined => {
    const id = val(item.xml, 'axId')
    if (!id) return
    const scale = item.scales[0]
    return {
      id, kind: AXIS[item.kind], crossesAxis: val(item.xml, 'crossAx'), position: item.position, title: titleSource(item.titles[0]),
      min: scale?.minimum, max: scale?.maximum, logBase: scale?.logBase,
      majorUnit: item.majorUnit, format: item.numberFormats[0]?.xml.attributes.formatCode,
      reversed: scale?.orientation === 'maxMin', hidden: flag(val(item.xml, 'delete')),
      majorGridlines: childOf(item.xml, 'majorGridlines') !== undefined,
    }
  }

  const groups = plot.groups.map(item => projectGroup(item, GROUP[item.kind]))
  for (const node of chartChildren(plot.xml)) {
    if (node.local.endsWith('Chart') && !Object.hasOwn(GROUP, node.local)) report()
  }
  if (!groups.length) {
    if (!issues.some(issue => issue.part === frame.part && issue.reason === 'unsupportedChart')) report()
    return
  }
  const axes = plot.axes.flatMap(item => {
    const axis = projectAxis(item)
    return axis ? [axis] : []
  })
  const legend = model.presentation?.legend
  const visibility = childOf(model.xml, 'plotVisOnly')
  const blanks = val(model.xml, 'dispBlanksAs')
  return {
    frame, groups, axes, title: titleSource(model.titles[0]),
    ...(model.presentation && { presentation: model.presentation }),
    ...(legend && { legend: { position: legend.position, overlay: legend.overlay ?? false } }),
    plotVisibleOnly: !visibility || flag(visibility.attributes.val, true),
    ...(blanks === 'gap' || blanks === 'span' || blanks === 'zero' ? { emptyCells: blanks } : {}),
    style: style(xml, childOf(xml.root, 'spPr'), theme),
  }
}

/**
 * Reads classic ChartML and ChartEx charts with groups, series, axes, cached points and basic fills and lines, matched to the frames of
 * `readXlsxDrawings` by `frame.id`.
 */
export async function readXlsxCharts(data: Uint8Array | ArrayBuffer, opts?: ReadXlsxOptions): Promise<XlsxCharts> {
  const pkg = await openDrawingPackage(data, opts)
  const issues: DrawingReadIssue[] = []
  const charts: XlsxChart[] = []
  let theme: string[] | undefined
  for await (const part of drawingParts(pkg, issues, false)) {
    for (const frame of chartFrames(part, issues)) {
      if (frame.kind !== 'chart') continue
      const xml = await pkg.archive.text(frame.part)
      if (xml === undefined) {
        issues.push({ sheet: frame.sheet, part: frame.part, reason: 'missingPart' })
        continue
      }
      theme ??= palette(await drawingTheme(pkg), undefined).theme
      const drawn = chart(xml, frame, theme, issues)
      if (drawn) charts.push(drawn)
    }
  }
  return { charts, issues }
}
