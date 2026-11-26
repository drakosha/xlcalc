import type { ChartPoint as SavedPoint, PlotDataRole, PlotDataSource } from '@oxset/ooxml/chartml'
import type { CellValue } from '../../contract.js'
import { ERROR_CODE } from '../../syntax/errors.js'
import { xmlNumber } from '../drawings/anchors.js'
import type { DrawingXmlNode } from '../drawings/xml.js'
import { ownEntry } from '../xml/scan.js'
import type { ChartPoint, ChartSource } from './types.js'

export interface Located {
  readonly xml: DrawingXmlNode
}

const whole = (value: number | undefined) => value !== undefined && Number.isSafeInteger(value) && value >= 0 ? value : undefined

function points(points: readonly SavedPoint<Located>[], numeric: boolean): ChartPoint[] {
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

function projectCache(
  points: ChartPoint[], levels: ChartPoint[][], declaredCount?: number, format?: string, reference?: string,
): ChartSource {
  const greatest = levels.reduce((max, level) => Math.max(max, level.at(-1)?.index ?? -1), points.at(-1)?.index ?? -1)
  const count = Math.max(declaredCount ?? 0, greatest + 1)
  return {
    count, points, ...(reference ? { reference } : {}), ...(format ? { format } : {}),
    ...(levels.length ? { levels } : {}),
  }
}

/** Convert shared saved data into the xlsx display API. Sort, coalesce indices and type chart errors here. */
export function projectPlotSource(
  sources: readonly PlotDataSource<Located>[], role: PlotDataRole, rich?: string,
): ChartSource | undefined {
  const matching = sources.filter(entry => entry.role === role)
  const reference = matching.map(entry => entry.formula?.trim() || entry.namedFormula?.trim()).find(Boolean)
  const caches = matching.flatMap(entry => entry.caches)
  const cache = caches.find(cache => cache.kind === 'number') ?? caches.find(cache => cache.kind === 'string') ?? caches[0]
  if (cache) {
    const numeric = cache.kind === 'number'
    const levels = cache.levels.map(level => points(level.points, numeric))
    const cached = levels[0] ?? points(cache.points, numeric)
    const hierarchy = cache.kind === 'multilevel' || levels.length > 1 ? levels : []
    return projectCache(cached, hierarchy, cache.count, cache.formatCode, reference)
  }
  const value = matching.find(entry => entry.text !== undefined)?.text ?? (rich || undefined)
  const numeric = role !== 'name' && role !== 'categories' && role !== 'color' && role !== 'entityId'
  if (value !== undefined) return projectCache([{ index: 0, value: numeric ? xmlNumber(value) ?? null : value }], [], 1, undefined, reference)
  if (reference) return { reference, count: 0, points: [] }
}
