import type { DrawingAnchor, DrawingMarker, XlsxDrawing } from '../drawings/types.js'
import { parseRange } from '../../structure/area.js'
import { projectPrintRect, type PrintRectProjection } from './project.js'
import type { PrintDeviceGeometry, PrintPage, PrintRect, PrintSetup, PrintSheetGeometry } from './types.js'

/** A drawing on a page: its full box in sheet points and its projected regions. */
export interface PrintDrawingProjection {
  drawing: XlsxDrawing
  /** The unrotated bounds in sheet points. */
  bounds: PrintRect
  /** Positions and clips on this page. A note is projected as a whole box. */
  regions: PrintRectProjection[]
}

/** The sheet's note print mode and the device geometry for `projectPrintDrawings`. */
export interface PrintDrawingOptions {
  setup?: Pick<PrintSetup, 'cellComments'>
  device?: PrintDeviceGeometry
}

/** A drawing anchor's rectangle in sheet points, for print or for display on screen; undefined when it has no extent. */
export function printDrawingBounds(anchor: DrawingAnchor, geometry: PrintSheetGeometry): PrintRect | undefined {
  return drawingBounds(anchor, geometry, 1)
}

function drawingBounds(anchor: DrawingAnchor, geometry: PrintSheetGeometry, scale: number, device?: PrintDeviceGeometry): PrintRect | undefined {
  if (anchor.kind === 'groupChild') {
    const frame = groupMemberFrame(anchor, geometry, scale, device)
    if (frame) return frameBounds(frame)
    return
  }
  if (anchor.kind === 'absolute') {
    const { x, y, width, height } = anchor.bounds
    if (width <= 0 || height <= 0) return
    return { x: x * scale, y: y * scale, width: width * scale, height: height * scale }
  }
  const mark = ({ row, col, x, y }: DrawingMarker) => {
    if (row < 1 || row > geometry.rows.count + 1 || col < 1 || col > geometry.columns.count + 1) return
    return {
      x: (device?.columnEdge?.(col, scale) ?? geometry.columns.edge(col) * scale) + x * scale,
      y: (device?.rowEdge?.(row, scale) ?? geometry.rows.edge(row) * scale) + y * scale,
    }
  }
  const from = mark(anchor.from)
  if (!from) return
  if (anchor.kind === 'oneCell') {
    const { width, height } = anchor.size
    if (width <= 0 || height <= 0) return
    return { ...from, width: width * scale, height: height * scale }
  }
  const to = mark(anchor.to)
  if (to && to.x > from.x && to.y > from.y) return { ...from, width: to.x - from.x, height: to.y - from.y }
}

interface Point {
  x: number
  y: number
}

interface FrameAxes {
  origin: Point
  horizontal: Point
  vertical: Point
}

function pointAt(frame: FrameAxes, x: number, y: number): Point {
  return {
    x: frame.origin.x + frame.horizontal.x * x + frame.vertical.x * y,
    y: frame.origin.y + frame.horizontal.y * x + frame.vertical.y * y,
  }
}

function transformAxes(
  frame: FrameAxes, aspect: number, degrees: number, flipX: boolean, flipY: boolean,
): FrameAxes {
  const angle = degrees * Math.PI / 180
  const cos = Math.cos(angle)
  const sin = Math.sin(angle)
  const horizontalSign = flipX ? -1 : 1
  const verticalSign = flipY ? -1 : 1
  // Convert the local rotation to normalized coordinates before applying ancestor scales.
  const center = pointAt(frame, 0.5, 0.5)
  const basis = { ...frame, origin: { x: 0, y: 0 } }
  const horizontal = pointAt(basis, horizontalSign * cos, horizontalSign * sin * aspect)
  const vertical = pointAt(basis, -verticalSign * sin / aspect, verticalSign * cos)
  return {
    origin: { x: center.x - (horizontal.x + vertical.x) / 2, y: center.y - (horizontal.y + vertical.y) / 2 },
    horizontal, vertical,
  }
}

function frameAspect(frame: FrameAxes): number {
  return Math.hypot(frame.horizontal.x, frame.horizontal.y) / Math.hypot(frame.vertical.x, frame.vertical.y)
}

function groupMemberFrame(
  anchor: Extract<DrawingAnchor, { kind: 'groupChild' }>, geometry: PrintSheetGeometry, scale: number, device?: PrintDeviceGeometry,
): FrameAxes | undefined {
  const { fractions, parent } = anchor
  if (!fractions || fractions.width <= 0 || fractions.height <= 0) return
  let frame: FrameAxes | undefined
  if (parent.kind === 'groupChild') {
    frame = groupMemberFrame(parent, geometry, scale, device)
  } else {
    const rect = drawingBounds(parent, geometry, scale, device)
    if (rect) frame = {
      origin: { x: rect.x, y: rect.y }, horizontal: { x: rect.width, y: 0 }, vertical: { x: 0, y: rect.height },
    }
  }
  if (!frame) return
  if (anchor.parentRotation || anchor.parentFlipX || anchor.parentFlipY) {
    const aspect = (parent.kind === 'groupChild' ? anchor.parentAspect : undefined) ?? frameAspect(frame)
    frame = transformAxes(frame, aspect, anchor.parentRotation ?? 0, anchor.parentFlipX ?? false, anchor.parentFlipY ?? false)
  }
  return {
    origin: pointAt(frame, fractions.x, fractions.y),
    horizontal: { x: frame.horizontal.x * fractions.width, y: frame.horizontal.y * fractions.width },
    vertical: { x: frame.vertical.x * fractions.height, y: frame.vertical.y * fractions.height },
  }
}

function frameBounds({ origin, horizontal, vertical }: FrameAxes): PrintRect {
  return {
    x: origin.x + Math.min(0, horizontal.x) + Math.min(0, vertical.x),
    y: origin.y + Math.min(0, horizontal.y) + Math.min(0, vertical.y),
    width: Math.abs(horizontal.x) + Math.abs(vertical.x),
    height: Math.abs(horizontal.y) + Math.abs(vertical.y),
  }
}

function rotatedBounds(bounds: PrintRect, rotation: number): PrintRect {
  const angle = rotation * Math.PI / 180
  const sin = Math.abs(Math.sin(angle))
  const cos = Math.abs(Math.cos(angle))
  const width = cos * bounds.width + sin * bounds.height
  const height = sin * bounds.width + cos * bounds.height
  return { x: bounds.x + (bounds.width - width) / 2, y: bounds.y + (bounds.height - height) / 2, width, height }
}

function printObjectBounds(drawing: XlsxDrawing, bounds: PrintRect, geometry: PrintSheetGeometry): PrintRect {
  if (!('rotation' in drawing) || !drawing.rotation) return bounds
  const anchor = drawing.anchor
  if (anchor.kind !== 'groupChild') return rotatedBounds(bounds, drawing.rotation)
  const frame = groupMemberFrame(anchor, geometry, 1)
  if (!frame) return bounds
  return frameBounds(transformAxes(frame, anchor.childAspect ?? frameAspect(frame), drawing.rotation, false, false))
}

function noteRegions(
  drawing: Extract<XlsxDrawing, { kind: 'note' }>, bounds: PrintRect,
  page: PrintPage, geometry: PrintSheetGeometry, device?: PrintDeviceGeometry,
): PrintRectProjection[] {
  const { scale } = page
  const box = drawingBounds(drawing.anchor, geometry, scale, device)
  if (!box) return []
  const regions: PrintRectProjection[] = []
  for (const region of page.regions) {
    const range = parseRange(region.range)!
    const originX = device?.columnEdge?.(range.c1 + 1, scale) ?? region.source.x * scale
    const originY = device?.rowEdge?.(range.r1 + 1, scale) ?? region.source.y * scale
    const x = box.x - originX
    const y = box.y - originY
    if (x >= region.target.width || x + box.width <= 0 || y >= region.target.height || y + box.height <= 0) continue
    // Excel draws the whole box where it intersects the printed grid, even on a page without its cell.
    const target = { ...box, x: region.target.x + x, y: region.target.y + y }
    if (!regions.some((previous) => previous.target.x === target.x && previous.target.y === target.y)) {
      regions.push({ source: bounds, target })
    }
  }
  return regions
}

/** Lay out drawings of the page's sheet in their stored drawing order. */
export function projectPrintDrawings(
  drawings: readonly XlsxDrawing[], page: PrintPage, geometry: PrintSheetGeometry, options: PrintDrawingOptions = {},
): PrintDrawingProjection[] {
  const out: PrintDrawingProjection[] = []
  for (const drawing of drawings) {
    if (drawing.hidden || !drawing.printable) continue
    if ('sheet' in page && page.sheet !== drawing.sheet) continue
    if (drawing.kind === 'note' && options.setup?.cellComments !== 'asDisplayed') continue
    const bounds = printDrawingBounds(drawing.anchor, geometry)
    if (!bounds) continue
    const regions = drawing.kind === 'note'
      ? noteRegions(drawing, bounds, page, geometry, options.device)
      : projectPrintRect(printObjectBounds(drawing, bounds, geometry), page, geometry, options.device)
    if (regions.length) out.push({ drawing, bounds, regions })
  }
  return out
}
