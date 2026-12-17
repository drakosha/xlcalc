import type { ChartDashboard, ClassicChartPresentation } from '@oxset/ooxml/chartml'
import type { CellValue } from '../../contract.js'
import type { ChartDrawing, DrawingReadIssue } from '../drawings/types.js'

/** A cached chart point: its index in the source (indexes can skip) and value. */
export interface ChartPoint {
  index: number
  value: CellValue
}

/** A chart's data source: its reference, point count, cached points and number format. */
export interface ChartSource {
  /** The chart's stored formula, for resolving its points against the current workbook. */
  reference?: string
  count: number
  points: ChartPoint[]
  /** Levels of a cached hierarchical category axis, in file order. */
  levels?: ChartPoint[][]
  format?: string
}

/** A chart element's basic fill and line as saved: colors as `#RRGGBB` or `none`, width in points. */
export interface ChartStyle {
  fill?: string
  stroke?: string
  strokeWidth?: number
}

/** A chart series: name, categories and values (or x and y for scatter), style and marker. */
export interface ChartSeries {
  name?: ChartSource
  categories?: ChartSource
  values?: ChartSource
  x?: ChartSource
  y?: ChartSource
  size?: ChartSource
  color?: ChartSource
  entityId?: ChartSource
  errorPlus?: ChartSource
  errorMinus?: ChartSource
  hidden?: boolean
  style?: ChartStyle
  marker?: { symbol?: string; size?: number }
}

/** The chart families declared by the classic ChartML plot area. */
export type ClassicChartFamily = 'area' | 'area3D' | 'bar' | 'bar3D' | 'bubble' | 'doughnut' |
  'line' | 'line3D' | 'ofPie' | 'pie' | 'pie3D' | 'radar' | 'scatter' | 'stock' | 'surface' | 'surface3D'

/** The series layouts declared by ChartEx, including an open category for extension layouts. */
export type ChartExFamily = 'boxWhisker' | 'clusteredColumn' | 'funnel' | 'paretoLine' |
  'regionMap' | 'sunburst' | 'treemap' | 'waterfall' | 'extended'

/** A group of series of one chart type, with the axes referenced by the file. */
export interface ChartGroup {
  type: ClassicChartFamily | ChartExFamily
  layout?: string
  axes: string[]
  series: ChartSeries[]
  direction?: string
  grouping?: string
  scatterStyle?: string
  radarStyle?: string
  ofPieType?: string
  gapWidth?: number
  holeSize?: number
}

/** A chart axis: kind, id and crossing axis, title, bounds, number format and visibility. */
export interface ChartAxis {
  kind: 'category' | 'date' | 'value' | 'series'
  id: string
  crossesAxis?: string
  position?: string
  title?: ChartSource
  min?: number
  max?: number
  logBase?: number
  majorUnit?: number
  format?: string
  reversed: boolean
  hidden: boolean
  majorGridlines: boolean
}

/** A chart read from ChartML or ChartEx, joined to its frame from `readXlsxDrawings` by `frame.id`. */
export interface XlsxChart {
  frame: ChartDrawing
  format?: 'extended'
  /** Saved layout, legend and 3-D settings of a classic ChartML chart. */
  presentation?: ClassicChartPresentation
  /** ChartEx dashboard declarations with their saved workbook bindings. */
  dashboards?: readonly ChartDashboard<ChartSource>[]
  title?: ChartSource
  legend?: { position?: string; overlay: boolean }
  groups: ChartGroup[]
  axes: ChartAxis[]
  plotVisibleOnly: boolean
  emptyCells?: 'gap' | 'span' | 'zero'
  style?: ChartStyle
}

/** A file's charts and the chart parts the reader skipped. */
export interface XlsxCharts {
  charts: XlsxChart[]
  issues: DrawingReadIssue[]
}

/** Current values for a chart's sources: a session, or a host reader that also resolves names. */
export interface ChartValueReader {
  /** A session satisfies this interface directly. */
  getValues(sheet: string, range: string): readonly (readonly CellValue[])[]
  /** Optionally evaluate a formula or name with the host's workbook context. Undefined keeps the file's cached points. */
  resolve?(reference: string, sheet: string): readonly CellValue[] | undefined
}
