import type { ShapeAppearance } from '@oxset/ooxml/drawingml'
import type { PrintRect, PrintSize } from '../print/types.js'

/** One-based worksheet lines, with offsets in points from the upper-left corner of the cell. */
export interface DrawingMarker {
  row: number
  col: number
  x: number
  y: number
}

/** Where a drawing sits: between two cells, at a cell with a size, or at an absolute position in points. */
export type DrawingAnchor =
  | { kind: 'twoCell'; from: DrawingMarker; to: DrawingMarker; editAs: 'twoCell' | 'oneCell' | 'absolute' }
  | { kind: 'oneCell'; from: DrawingMarker; size: PrintSize }
  | { kind: 'absolute'; bounds: PrintRect }
  | GroupChildAnchor

/** A member positioned in its parent group's child coordinate space. */
export interface GroupChildAnchor {
  kind: 'groupChild'
  parent: DrawingAnchor
  /** Position and size as fractions of the parent group's child extent. */
  fractions?: PrintRect
  /** The ratio of the enclosing group's saved width to height, before ancestor transforms. */
  parentAspect?: number
  /** The member's saved aspect ratio before its group scales either axis. */
  childAspect?: number
  parentRotation?: number
  parentFlipX?: boolean
  parentFlipY?: boolean
}

interface DrawingFrame {
  /** The sheet part, drawing part and position, stable between readers of the same file. */
  id: string
  sheet: string
  sheetKind: 'worksheet' | 'chartsheet'
  anchor: DrawingAnchor
  name?: string
  hidden: boolean
  printable: boolean
}

/** An embedded picture over the grid, its part loaded by `readImage`. */
export interface PictureDrawing extends DrawingFrame {
  kind: 'picture'
  part: string
  contentType?: string
  alt?: string
  /** Clockwise degrees around the center of the picture. */
  rotation?: number
  flipX?: boolean
  flipY?: boolean
  /** Fractions trimmed from each edge of the original image. */
  crop?: { left: number; top: number; right: number; bottom: number }
  appearance?: ShapeAppearance<XlsxMarkupSource>
}

/** A note's box from the VML drawing; its text is the cell's `note`. */
export interface NoteDrawing extends DrawingFrame {
  kind: 'note'
  /** Cell whose note text the workbook supplies. */
  cell: string
  fill?: string
  stroke?: string
}

/** A chart frame, its ChartML part read by `readXlsxCharts`. */
export interface ChartDrawing extends DrawingFrame {
  kind: 'chart'
  part: string
  rotation?: number
  flipX?: boolean
  flipY?: boolean
}

/** Offsets in the UTF-16 text returned for the containing part by `readXlsxDrawingMarkup`. */
export interface XlsxMarkupSource {
  readonly part: string
  readonly start: number
  readonly end: number
}

interface DrawingShape extends DrawingFrame {
  source: XlsxMarkupSource
  alt?: string
  /** Clockwise degrees around the center of the anchor box. */
  rotation?: number
  flipX?: boolean
  flipY?: boolean
  graphicDataUri?: string
  relationshipId?: string
  appearance?: ShapeAppearance<XlsxMarkupSource>
}

/** An anchored DrawingML object and its location in the detailed drawing markup. */
export type ShapeDrawing = (DrawingShape & { kind: 'shape' | 'connector' | 'graphicFrame' | 'contentPart' }) | GroupDrawing

/** A drawing group whose members are returned in declaration order. */
export interface GroupDrawing extends DrawingShape {
  kind: 'group'
  children: (PictureDrawing | ChartDrawing | ShapeDrawing)[]
}

/** An anchored picture, note, chart, or other DrawingML object on a sheet. */
export type XlsxDrawing = PictureDrawing | NoteDrawing | ChartDrawing | ShapeDrawing

/** A drawing the reader skipped: a bad anchor, a missing or external part, an unsupported drawing or chart. */
export interface DrawingReadIssue {
  sheet: string
  part: string
  reason: 'invalidAnchor' | 'missingPart' | 'externalImage' | 'unsupportedDrawing' | 'unsupportedChart'
}

/** A file's drawings in drawing order, the skipped ones, and the loader of picture bytes. */
export interface XlsxDrawings {
  drawings: XlsxDrawing[]
  issues: DrawingReadIssue[]
  /** Load a reported picture's part within the archive limits. The returned bytes are shared. */
  readImage(part: string): Promise<Uint8Array | undefined>
}
