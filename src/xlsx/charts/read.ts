/** ChartML types, axes, styles, and data references with their saved caches. */
import { isChartNamespace, readClassicChart } from 'ooxml-core/chartml'
import type { ChartAxis as ParsedAxis, ChartData, ChartGroup as ParsedGroup, ChartPoint as ParsedPoint, ChartSeries as ParsedSeries, ChartText } from 'ooxml-core/chartml'
import { isDrawingNamespace, readSolidFill, rgbHex } from 'ooxml-core/drawingml'
import type { CellValue } from '../../contract.js'
import { ERROR_CODE } from '../../syntax/errors.js'
import { xmlNumber } from '../drawings/anchors.js'
import { drawingParts, drawingTheme, openDrawingPackage } from '../drawings/package.js'
import { frames } from '../drawings/read.js'
import type { ChartDrawing, DrawingReadIssue } from '../drawings/types.js'
import { drawingXml, type DrawingXml, type DrawingXmlNode } from '../drawings/xml.js'
import { palette } from '../styles/color.js'
import type { ReadXlsxOptions } from '../types.js'
import { flag, ownEntry } from '../xml/scan.js'
import type { ChartAxis, ChartGroup, ChartPoint, ChartSeries, ChartSource, ChartStyle, XlsxChart, XlsxCharts } from './types.js'

const GROUP: Readonly<Record<string, ChartGroup['type']>> = {
  barChart: 'bar', lineChart: 'line', areaChart: 'area', pieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter',
}
const AXIS: Readonly<Record<string, ChartAxis['kind']>> = {
  catAx: 'category', dateAx: 'date', valAx: 'value', serAx: 'series',
}

interface Located {
  readonly xml: DrawingXmlNode
}

const whole = (value: number | undefined) => value !== undefined && Number.isSafeInteger(value) && value >= 0 ? value : undefined

function points(points: readonly ParsedPoint<Located>[], numeric: boolean): ChartPoint[] {
  const byIndex = new Map<number, CellValue>()
  for (const point of points) {
    const index = point.index ?? whole(xmlNumber(point.xml.attributes.idx))
    if (index === undefined || point.value === undefined) continue
    const error = numeric ? ownEntry(ERROR_CODE, point.value) : undefined
    const value = numeric ? point.number ?? xmlNumber(point.value) ?? null : point.value
    byIndex.set(index, error ? { error } : value)
  }
  return [...byIndex].sort(([a], [b]) => a - b).map(([index, value]) => ({ index, value }))
}

function chartSource(data: ChartData<Located> | undefined, numeric = false, rich?: string): ChartSource | undefined {
  const formula = data?.sources.find(source => source.formula !== undefined)?.formula?.trim()
  const reference = formula ? { reference: formula } : {}
  const caches = data?.sources.flatMap(source => source.caches) ?? []
  const cache = caches.find(cache => cache.kind === 'number') ?? caches.find(cache => cache.kind === 'string') ?? caches[0]
  if (cache) {
    const levels = cache.levels.map(level => points(level.points, false))
    const cached = levels[0] ?? points(cache.points, cache.kind === 'number')
    const greatest = levels.reduce((max, level) => Math.max(max, level.at(-1)?.index ?? -1), cached.at(-1)?.index ?? -1)
    const count = Math.max(cache.count ?? 0, greatest + 1)
    const format = cache.formatCode
    return { ...reference, count, points: cached, ...(format ? { format } : {}), ...(levels.length ? { levels } : {}) }
  }
  const value = data?.text ?? (rich || undefined)
  if (value !== undefined) {
    return { ...reference, count: 1, points: [{ index: 0, value: numeric ? xmlNumber(value) ?? null : value }] }
  }
  if (formula) return { reference: formula, count: 0, points: [] }
}

function titleSource(title: ChartText<Located> | undefined): ChartSource | undefined {
  return title && chartSource(title.data[0], false, title.paragraphs.join(''))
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
  const parsed = readClassicChart(xml.root, { xml, locate: node => ({ xml: node }), richText: node => richText(xml, node) })
  const model = parsed?.charts[0]
  const plot = model?.plotAreas[0]
  if (!model || !plot) {
    report()
    return
  }

  const projectSeries = (item: ParsedSeries<Located>): ChartSeries => {
    const data = (role: ChartData<Located>['role']) => item.data.find(entry => entry.role === role)
    const marker = childOf(item.xml, 'marker')
    return {
      name: chartSource(data('tx')),
      categories: chartSource(data('cat')),
      values: chartSource(data('val'), true),
      x: chartSource(data('xVal'), true),
      y: chartSource(data('yVal'), true),
      style: style(xml, childOf(item.xml, 'spPr'), theme),
      ...(marker && marker.end !== marker.open ? { marker: { symbol: val(marker, 'symbol'), size: xmlNumber(val(marker, 'size')) } } : {}),
    }
  }
  const projectGroup = (item: ParsedGroup<Located>, type: ChartGroup['type']): ChartGroup => {
    const ordered = item.series.map((series, index) => ({ series, order: series.order ?? xmlNumber(val(series.xml, 'order')) ?? index }))
    ordered.sort((a, b) => a.order - b.order)
    return {
      type, axes: chartChildren(item.xml).flatMap(node => node.local === 'axId' && node.attributes.val ? [node.attributes.val] : []),
      series: ordered.map(entry => projectSeries(entry.series)),
      direction: item.direction, grouping: item.grouping, scatterStyle: val(item.xml, 'scatterStyle'),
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

  const groups = plot.groups.flatMap(item => {
    const type = ownEntry(GROUP, item.kind)
    return type ? [projectGroup(item, type)] : []
  })
  for (const node of chartChildren(plot.xml)) {
    if (node.local.endsWith('Chart') && !ownEntry(GROUP, node.local)) report()
  }
  if (!groups.length) {
    if (!issues.some(issue => issue.part === frame.part && issue.reason === 'unsupportedChart')) report()
    return
  }
  const axes = plot.axes.flatMap(item => {
    const axis = projectAxis(item)
    return axis ? [axis] : []
  })
  const legend = childOf(model.xml, 'legend')
  const visibility = childOf(model.xml, 'plotVisOnly')
  const blanks = val(model.xml, 'dispBlanksAs')
  return {
    frame, groups, axes, title: titleSource(model.titles[0]),
    ...(legend ? { legend: { position: val(legend, 'legendPos'), overlay: flag(val(legend, 'overlay')) } } : {}),
    plotVisibleOnly: !visibility || flag(visibility.attributes.val, true),
    ...(blanks === 'gap' || blanks === 'span' || blanks === 'zero' ? { emptyCells: blanks } : {}),
    style: style(xml, childOf(xml.root, 'spPr'), theme),
  }
}

/**
 * Reads a file's charts: groups, series, axes, cached points and basic fills and lines, matched to the frames of
 * `readXlsxDrawings` by `frame.id`.
 */
export async function readXlsxCharts(data: Uint8Array | ArrayBuffer, opts?: ReadXlsxOptions): Promise<XlsxCharts> {
  const pkg = await openDrawingPackage(data, opts)
  const issues: DrawingReadIssue[] = []
  const charts: XlsxChart[] = []
  let theme: string[] | undefined
  for await (const part of drawingParts(pkg, issues, false)) {
    for (const frame of frames(part, issues, true)) {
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
