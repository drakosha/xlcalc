import { extendedDashboards, extendedDatasets, extendedSeriesSources, readExtendedChart, type ChartContext, type ExtendedChartText, type PlotDataRole } from '@oxset/ooxml/chartml'
import type { ChartDrawing } from '../drawings/types.js'
import type { DrawingXml, DrawingXmlNode } from '../drawings/xml.js'
import { flag, ownEntry } from '../xml/scan.js'
import { projectPlotSource, type Located } from './saved-data.js'
import type { ChartExFamily, ChartSeries, ChartSource, ChartStyle, XlsxChart } from './types.js'

const families: Readonly<Record<string, ChartExFamily>> = {
  boxWhisker: 'boxWhisker', clusteredColumn: 'clusteredColumn', funnel: 'funnel', paretoLine: 'paretoLine',
  regionMap: 'regionMap', sunburst: 'sunburst', treemap: 'treemap', waterfall: 'waterfall',
}

function titleSource(title: ExtendedChartText<Located> | undefined): ChartSource | undefined {
  if (!title) return
  return projectPlotSource([{ role: 'name', text: title.value, formula: title.formula?.value, caches: [] }], 'name', title.paragraphs.join(''))
}

export function projectExtendedChart(
  frame: ChartDrawing, context: ChartContext<DrawingXmlNode, Located> & { xml: DrawingXml },
  readStyle: (node: DrawingXmlNode | undefined) => ChartStyle | undefined,
): XlsxChart | undefined {
  const model = readExtendedChart(context.xml.root, { ...context, literalText: context.xml.literalText })
  if (!model) return
  const chart = model.charts[0]
  const datasets = extendedDatasets(model.data)
  const dashboards = extendedDashboards(model.dashboardModels ?? [], datasets).map(dashboard => ({
    ...dashboard,
    bindings: dashboard.bindings.map(({ data, ...binding }) => ({
      ...binding,
      ...(data && { data: projectPlotSource([data], data.role) }),
    })),
  }))
  if (!chart && !dashboards.length) return
  const childOf = (node: DrawingXmlNode, local: string) => context.xml.children(node).find(child => child.ns === context.xml.root.ns && child.local === local)
  const groups = chart?.plotAreas.flatMap(plot => plot.regions.flatMap(region => region.series.map(item => {
    const inputs = extendedSeriesSources(item, datasets)
    const series: ChartSeries = {}
    const roles = new Set<PlotDataRole>(inputs.map(input => input.role))
    for (const role of roles) series[role] = projectPlotSource(inputs, role)
    const style = readStyle(childOf(item.xml, 'spPr'))
    if (style) series.style = style
    if (item.hidden !== undefined) series.hidden = item.hidden
    const type = ownEntry(families, item.layout ?? '') ?? 'extended'
    const axes = item.axisIds.flatMap(id => id === undefined ? [] : [String(id)])
    return { type, layout: item.layout, axes, series: [series] }
  }))) ?? []
  const axes = chart?.plotAreas.flatMap(plot => plot.axes.flatMap(axis => {
    if (axis.id === undefined) return []
    const scale = axis.valueScales[0]
    return [{
      id: String(axis.id), kind: scale ? 'value' as const : 'category' as const, title: titleSource(axis.titles[0]),
      min: scale?.minimum, max: scale?.maximum, majorUnit: scale?.majorUnit,
      reversed: false, hidden: axis.hidden ?? false, majorGridlines: false,
    }]
  })) ?? []
  const legend = chart && childOf(chart.xml, 'legend')
  const style = readStyle(childOf(context.xml.root, 'spPr'))
  return {
    frame, format: 'extended', title: titleSource(chart?.titles[0]), groups, axes, plotVisibleOnly: true,
    ...(dashboards.length && { dashboards }),
    ...(legend && { legend: { position: legend.attributes.pos ?? 'r', overlay: flag(legend.attributes.overlay) } }),
    ...(style && { style }),
  }
}
