import type { DrawingTransform } from '@oxset/ooxml/drawingml'
import { MAX_COLS, MAX_ROWS } from '../../model.js'
import { attrsOf, childrenOf, type Placed } from '../keep/xml.js'
import { element, flag } from '../xml/scan.js'
import type { DrawingAnchor, DrawingMarker, GroupChildAnchor } from './types.js'

const EMU_PER_POINT = 12700
const POINTS_PER_PIXEL = 0.75

export function xmlNumber(text: string | null | undefined): number | undefined {
  if (!text?.trim()) return undefined
  const value = Number(text)
  return Number.isFinite(value) ? value : undefined
}

function marker(row: number | undefined, col: number | undefined, x: number | undefined, y: number | undefined, units: number): DrawingMarker | undefined {
  if (row === undefined || col === undefined || x === undefined || y === undefined) return
  if (!Number.isInteger(row) || row < 0 || row >= MAX_ROWS || !Number.isInteger(col) || col < 0 || col >= MAX_COLS) return
  return { row: row + 1, col: col + 1, x: x * units, y: y * units }
}

function drawingMarker(xml: string, child: Placed | undefined): DrawingMarker | undefined {
  if (!child) return
  const text = xml.slice(child.open, child.end)
  const at = (name: string) => xmlNumber(element(text, name)?.body)
  return marker(at('row'), at('col'), at('colOff'), at('rowOff'), 1 / EMU_PER_POINT)
}

function extentInPoints(raw: string | undefined, transformed: string | undefined): number | undefined {
  const saved = xmlNumber(raw)
  if (saved === undefined || saved < 0) return
  // MS-OI29500 §2.1.1364 and §2.1.1604. Office uses the transform for a zero extent.
  const fallback = saved === 0 ? xmlNumber(transformed) : undefined
  return (fallback !== undefined && fallback > 0 ? fallback : saved) / EMU_PER_POINT
}

export function anchorOf(
  xml: string, anchor: Placed, transformedSize?: { width?: string; height?: string },
): DrawingAnchor | undefined {
  const children = childrenOf(xml, anchor)
  const child = (name: string) => children.find((node) => node.local === name)
  const from = drawingMarker(xml, child('from'))
  if (anchor.local === 'twoCellAnchor') {
    const to = drawingMarker(xml, child('to'))
    if (!from || !to) return
    const edit = attrsOf(xml, anchor).editAs
    const editAs = edit === 'oneCell' || edit === 'absolute' ? edit : 'twoCell'
    return { kind: 'twoCell', from, to, editAs }
  }
  const extent = child('ext')
  if (!extent) return
  const extentAttrs = attrsOf(xml, extent)
  const width = extentInPoints(extentAttrs.cx, transformedSize?.width)
  const height = extentInPoints(extentAttrs.cy, transformedSize?.height)
  if (width === undefined || height === undefined) return
  const size = { width, height }
  if (anchor.local === 'oneCellAnchor') return from && { kind: 'oneCell', from, size }
  const position = child('pos')
  if (!position) return
  const positionAttrs = attrsOf(xml, position)
  const x = xmlNumber(positionAttrs.x)
  const y = xmlNumber(positionAttrs.y)
  if (x !== undefined && y !== undefined) return { kind: 'absolute', bounds: { x: x / EMU_PER_POINT, y: y / EMU_PER_POINT, ...size } }
}

/** Map saved child offsets into the parent's DrawingML child coordinate box. */
export function groupChildAnchor(
  parent: DrawingAnchor, group: DrawingTransform<unknown> | undefined, child: DrawingTransform<unknown> | undefined,
): GroupChildAnchor {
  const anchor: GroupChildAnchor = { kind: 'groupChild', parent }
  if (!group) return anchor
  const parentWidth = xmlNumber(group.extents[0]?.width)
  const parentHeight = xmlNumber(group.extents[0]?.height)
  if (parentWidth && parentWidth > 0 && parentHeight && parentHeight > 0) {
    anchor.parentAspect = parentWidth / parentHeight
  }
  const rotation = xmlNumber(group.rotation)
  if (rotation) anchor.parentRotation = rotation / 60000
  if (flag(group.flipHorizontal)) anchor.parentFlipX = true
  if (flag(group.flipVertical)) anchor.parentFlipY = true

  const originX = xmlNumber(group.childOffsets[0]?.x ?? group.offsets[0]?.x)
  const originY = xmlNumber(group.childOffsets[0]?.y ?? group.offsets[0]?.y)
  const groupWidth = xmlNumber(group.childExtents[0]?.width) || parentWidth
  const groupHeight = xmlNumber(group.childExtents[0]?.height) || parentHeight
  const x = xmlNumber(child?.offsets[0]?.x)
  const y = xmlNumber(child?.offsets[0]?.y)
  const width = xmlNumber(child?.extents[0]?.width)
  const height = xmlNumber(child?.extents[0]?.height)
  if (originX === undefined || originY === undefined || !groupWidth || !groupHeight || groupWidth < 0 || groupHeight < 0) return anchor
  if (x === undefined || y === undefined || width === undefined || height === undefined || width < 0 || height < 0) return anchor
  if (width > 0 && height > 0) anchor.childAspect = width / height
  anchor.fractions = {
    x: (x - originX) / groupWidth, y: (y - originY) / groupHeight,
    width: width / groupWidth, height: height / groupHeight,
  }
  return anchor
}

export function vmlAnchor(text: string | null | undefined): DrawingAnchor | undefined {
  const values = text?.split(',').map(xmlNumber)
  if (values?.length !== 8) return
  const [left, x, top, y, right, endX, bottom, endY] = values
  const from = marker(top, left, x, y, POINTS_PER_PIXEL)
  const to = marker(bottom, right, endX, endY, POINTS_PER_PIXEL)
  if (from && to) return { kind: 'twoCell', from, to, editAs: 'twoCell' }
}


const vmlUnitPoints: Readonly<Record<string, number>> = {
  pt: 1, px: POINTS_PER_PIXEL, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12,
}

function vmlPoints(value: string | undefined): number | undefined {
  const match = value && /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(pt|px|in|cm|mm|pc)?$/i.exec(value)
  if (!match) return
  const result = Number(match[1]) * vmlUnitPoints[match[2]?.toLowerCase() ?? 'px']
  if (Number.isFinite(result)) return result
}

/** Legacy note boxes can store their rectangle in VML style instead of x:Anchor. */
export function vmlStyleAnchor(style: string): DrawingAnchor | undefined {
  const values = new Map<string, string>()
  for (const declaration of style.split(';')) {
    const colon = declaration.indexOf(':')
    if (colon < 0) continue
    values.set(declaration.slice(0, colon).trim().toLowerCase(), declaration.slice(colon + 1).trim())
  }
  const position = values.get('position')?.toLowerCase()
  if (position !== undefined && position !== 'absolute') return
  const x = vmlPoints(values.get('margin-left') ?? values.get('left'))
  const y = vmlPoints(values.get('margin-top') ?? values.get('top'))
  const width = vmlPoints(values.get('width'))
  const height = vmlPoints(values.get('height'))
  if (x === undefined || y === undefined || width === undefined || height === undefined || width < 0 || height < 0) return
  return { kind: 'absolute', bounds: { x, y, width, height } }
}
