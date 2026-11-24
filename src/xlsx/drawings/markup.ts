import { readDrawingMarkup, type MarkupElement } from 'ooxml-core/drawingml'
import { relsOf, type Rel } from '../read/package.js'
import type { ReadXlsxOptions } from '../types.js'
import { markupXml } from './markup-xml.js'
import { drawingParts, openDrawingPackage, packageContentTypes } from './package.js'
import type { DrawingReadIssue } from './types.js'
import { drawingXml } from './xml.js'

/** Offsets in the UTF-16 text returned for the containing part. */
export interface XlsxMarkupSource {
  readonly part: string
  readonly start: number
  readonly end: number
}

/** A relationship declared by the source part. Internal targets are package paths. */
export interface XlsxMarkupRelationship {
  readonly id: string
  readonly kind: string
  readonly target: string
  readonly external: boolean
}

/** One XML part, its source text, decoded root and package relationships. */
export interface XlsxMarkupPart {
  readonly name: string
  readonly text: string
  readonly root: MarkupElement<XlsxMarkupSource>
  readonly relationships: readonly XlsxMarkupRelationship[]
}

/** The workbook’s drawing-related XML parts and issues loading their targets. */
export interface XlsxDrawingMarkup {
  readonly parts: readonly XlsxMarkupPart[]
  readonly issues: readonly DrawingReadIssue[]
}

interface PendingPart {
  name: string
  sheet: string
  xml?: string
  rels?: readonly Rel[]
}

/** Read the drawing, theme, chart and related XML parts reachable in the workbook package. */
export async function readXlsxDrawingMarkup(data: Uint8Array | ArrayBuffer, opts?: ReadXlsxOptions): Promise<XlsxDrawingMarkup> {
  const pkg = await openDrawingPackage(data, opts)
  const issues: DrawingReadIssue[] = []
  const parts: XlsxMarkupPart[] = []
  const pending: PendingPart[] = []
  const queued = new Set<string>()
  const contentType = await packageContentTypes(pkg.archive)
  const enqueue = (entry: PendingPart) => {
    const id = entry.name.toLowerCase()
    if (queued.has(id)) return
    queued.add(id)
    pending.push(entry)
  }

  for await (const part of drawingParts(pkg, issues, false)) {
    enqueue({ name: part.part, sheet: part.sheet.name, xml: part.xml, rels: part.rels })
  }
  for (const relationship of pkg.workbookRels) {
    if (relationship.kind === 'theme' && !relationship.external) enqueue({ name: relationship.target, sheet: '' })
  }

  for (const entry of pending) {
    const text = entry.xml ?? await pkg.archive.text(entry.name)
    if (text === undefined) {
      issues.push({ sheet: entry.sheet, part: entry.name, reason: 'missingPart' })
      continue
    }
    const xml = drawingXml(text)
    if (!xml) continue
    const root = await readDrawingMarkup(markupXml(text, xml), xml.root, node => ({
      part: entry.name, start: node.start, end: node.end,
    }))
    if (!root) continue
    const relationships = entry.rels ?? await relsOf(pkg.archive, entry.name)
    parts.push({ name: entry.name, text, root, relationships })
    for (const relationship of relationships) {
      if (relationship.external) continue
      const type = contentType(relationship.target)
      const xmlPart = type?.endsWith('+xml') || type === 'application/xml' || type === 'text/xml' || /\.xml$/i.test(relationship.target)
      if (xmlPart) enqueue({ name: relationship.target, sheet: entry.sheet })
    }
  }

  return { parts, issues }
}
