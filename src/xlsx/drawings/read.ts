import { choicePrefixes, selectAlternateContent } from '@oxset/ooxml/compatibility'
import { isChartReference, isDrawingNamespace, readPictureFill, readShapeAppearance, readTransform, relationshipId, type DrawingPercentage, type DrawingTransform, type ShapeAppearance } from '@oxset/ooxml/drawingml'
import { formatAddress, MAX_COLS, MAX_ROWS } from '../../model.js'
import type { ReadXlsxOptions } from '../types.js'
import { attributes, element, elements, flag, ownEntry } from '../xml/scan.js'
import { decodeXml } from '../xml/text.js'
import { anchorOf, groupChildAnchor, vmlAnchor, vmlStyleAnchor, xmlNumber } from './anchors.js'
import { drawingParts, openDrawingPackage, packageContentTypes, type DrawingPart } from './package.js'
import type { ChartDrawing, DrawingAnchor, DrawingReadIssue, NoteDrawing, PictureDrawing, ShapeDrawing, XlsxDrawing, XlsxDrawings, XlsxMarkupSource } from './types.js'
import { drawingXml, type DrawingXml, type DrawingXmlNode } from './xml.js'

const drawingNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const strictDrawingNamespace = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing'
const drawing2010Namespace = 'http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing'
const objectKinds: Readonly<Record<string, ShapeDrawing['kind'] | 'picture'>> = {
  pic: 'picture', sp: 'shape', grpSp: 'group', cxnSp: 'connector', graphicFrame: 'graphicFrame', contentPart: 'contentPart',
}
const nonVisualNames: Readonly<Record<string, string>> = {
  pic: 'nvPicPr', sp: 'nvSpPr', grpSp: 'nvGrpSpPr', cxnSp: 'nvCxnSpPr', graphicFrame: 'nvGraphicFramePr',
}

const compatibilityNamespace = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const chartExNamespace = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
// Excel gates this frame on the 2015 namespace even when its reference and part use the base vocabulary.
const chartEx2015Namespace = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex'

function drawingChildren(xml: DrawingXml, node: DrawingXmlNode): readonly DrawingXmlNode[] {
  return xml.children(node).flatMap(child => {
    if (child.ns !== compatibilityNamespace || child.local !== 'AlternateContent') return [child]
    const branches = xml.children(child).filter(branch => branch.ns === compatibilityNamespace)
    const choices = branches.filter(branch => branch.local === 'Choice')
    const fallback = branches.find(branch => branch.local === 'Fallback')
    const selected = selectAlternateContent(choices, fallback, branch => {
      const prefixes = choicePrefixes(xml.attribute(branch, '', 'Requires'))
      return prefixes.map(prefix => branch.namespaces.get(prefix))
    }, ns => ns === chartEx2015Namespace || ns === drawing2010Namespace ||
      ns === drawingNamespace || ns === strictDrawingNamespace ||
      isChartReference({ ns, local: 'chart' }) || isDrawingNamespace(ns))
    return selected ? drawingChildren(xml, selected.node) : []
  })
}

function chartReference(xml: DrawingXml, frame: DrawingXmlNode): DrawingXmlNode | undefined {
  const pending = [frame]
  while (pending.length) {
    const node = pending.pop()!
    if (isChartReference(node)) return node
    const children = drawingChildren(xml, node)
    for (let index = children.length - 1; index >= 0; index--) pending.push(children[index])
  }
}

function cropFraction(side: DrawingPercentage | undefined): number {
  if (!side) return 0
  if (side.unit === 'percent') return (side.value ?? 0) / 100
  return (xmlNumber(side.raw) ?? 0) / 100000
}

interface DrawingReadAdapter {
  appearance(
    access: DrawingXml, shape: DrawingXmlNode | undefined, properties: DrawingXmlNode[],
    sourceOf: (node: DrawingXmlNode) => XlsxMarkupSource,
  ): ShapeAppearance<XlsxMarkupSource> | undefined
  picture(
    access: DrawingXml, part: DrawingPart, properties: DrawingXmlNode[],
    report: (reason: DrawingReadIssue['reason']) => void,
  ): { part: string; crop?: PictureDrawing['crop'] } | undefined
}

function scanFrames(part: DrawingPart, issues: DrawingReadIssue[], adapter?: DrawingReadAdapter): Exclude<XlsxDrawing, NoteDrawing>[] {
  const onlyCharts = adapter === undefined
  const { xml, sheet } = part
  const access = drawingXml(xml)
  if (!access) return []
  const root = access.root
  if (root.ns !== drawingNamespace && root.ns !== strictDrawingNamespace) return []
  const sourceOf = (node: DrawingXmlNode) => ({ part: part.part, start: node.start, end: node.end })
  const hostNode = (node: DrawingXmlNode) => node.ns === root.ns
  const drawings: Exclude<XlsxDrawing, NoteDrawing>[] = []
  const charts: ChartDrawing[] = []
  const isObject = (node: DrawingXmlNode) =>
    (hostNode(node) && Object.hasOwn(objectKinds, node.local)) ||
    (node.ns === drawing2010Namespace && node.local === 'contentPart')
  const report = (reason: DrawingReadIssue['reason']) => issues.push({ sheet: sheet.name, part: part.part, reason })
  const readObject = (
    object: DrawingXmlNode, id: string, inherited: { hidden: boolean; printable: boolean },
    locate: (transform: DrawingTransform<DrawingXmlNode> | undefined) => DrawingAnchor | undefined,
  ): Exclude<XlsxDrawing, NoteDrawing> | undefined => {
    const objectKind = ownEntry(objectKinds, object.local)
    const reference = objectKind === 'graphicFrame' ? chartReference(access, object) : undefined
    const kind = reference ? 'chart' : objectKind
    if (!kind || (onlyCharts && kind !== 'chart' && kind !== 'group')) return

    const properties = access.children(object).filter(child => child.ns === object.ns)
    const shape = properties.find(node => node.local === 'spPr' || node.local === 'grpSpPr')
    const xfrm = properties.find(node => node.local === 'xfrm') ?? (shape && access.children(shape)
      .find(node => node.local === 'xfrm' && isDrawingNamespace(node.ns)))
    const transform = xfrm && readTransform(access, xfrm)
    const anchor = locate(transform)
    if (!anchor) {
      report('invalidAnchor')
      return
    }

    const nonVisualName = ownEntry(nonVisualNames, object.local)
    const nonVisual = nonVisualName && properties.find(node => node.local === nonVisualName)
    const info = nonVisual && access.children(nonVisual).find(node => hostNode(node) && node.local === 'cNvPr')
    const { name, descr, hidden } = info ? info.attributes : {}
    const frame = {
      id, sheet: sheet.name, sheetKind: sheet.kind, anchor,
      ...(name === undefined ? {} : { name: decodeXml(name) }),
      hidden: inherited.hidden || flag(hidden), printable: inherited.printable,
    }
    const rotation = xmlNumber(transform?.rotation)
    const orientation = {
      ...(rotation ? { rotation: rotation / 60000 } : {}),
      ...(flag(transform?.flipHorizontal) ? { flipX: true } : {}),
      ...(flag(transform?.flipVertical) ? { flipY: true } : {}),
    }
    const alternativeText = descr === undefined ? {} : { alt: decodeXml(descr) }
    const source = sourceOf(object)
    const appearance = !adapter || kind === 'chart' ? undefined : adapter.appearance(access, shape, properties, sourceOf)
    const appearanceFields = appearance ? { appearance } : {}
    if (kind === 'group') {
      const members = drawingChildren(access, object).filter(isObject)
      const children = members.flatMap((member, index) => {
        const drawing = readObject(member, id + '#' + index, frame, child => groupChildAnchor(anchor, transform, child))
        return drawing ? [drawing] : []
      })
      return { ...frame, kind, source, children, ...orientation, ...alternativeText, ...appearanceFields }
    }
    if (kind === 'chart') {
      const relationship = reference ? relationshipId(access, reference, 'id') : undefined
      const relationshipKind = reference?.ns === chartExNamespace ? 'chartEx' : 'chart'
      const rel = part.rels.find((link) => link.id === relationship && link.kind === relationshipKind)
      if (!rel || rel.external) {
        report('missingPart')
        return
      }
      const drawing: ChartDrawing = { ...frame, kind, part: rel.target, ...orientation }
      if (onlyCharts) charts.push(drawing)
      return drawing
    }
    if (kind !== 'picture') {
      const graphic = kind === 'graphicFrame' ? access.children(object)
        .find(node => node.local === 'graphic' && isDrawingNamespace(node.ns)) : undefined
      const graphicData = graphic && access.children(graphic)
        .find(node => node.local === 'graphicData' && isDrawingNamespace(node.ns))
      const graphicDataUri = graphicData && access.attribute(graphicData, '', 'uri')
      const relId = kind === 'contentPart' ? relationshipId(access, object, 'id') : undefined
      return {
        ...frame, kind, source, ...orientation, ...alternativeText, ...appearanceFields,
        ...(graphicDataUri !== undefined && { graphicDataUri }),
        ...(relId !== undefined && { relationshipId: relId }),
      }
    }
    const picture = adapter?.picture(access, part, properties, report)
    if (!picture) return
    return {
      ...frame, kind: 'picture', part: picture.part, ...orientation, ...alternativeText, ...appearanceFields,
      ...(picture.crop ? { crop: picture.crop } : {}),
    }
  }
  for (const [index, item] of access.children(root).entries()) {
    if (!hostNode(item) || item.local === 'extLst') continue
    if (!['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'].includes(item.local)) {
      if (!onlyCharts) report('unsupportedDrawing')
      continue
    }
    const children = drawingChildren(access, item)
    const object = children.find(isObject)
    if (!object) {
      if (!onlyCharts) report('unsupportedDrawing')
      continue
    }
    const client = children.find(node => hostNode(node) && node.local === 'clientData')
    const printable = !client || flag(client.attributes.fPrintsWithSheet, true)
    const id = sheet.part + '#' + part.part + '#' + index
    const drawing = readObject(object, id, { hidden: false, printable }, transform => anchorOf(xml, item, transform?.extents[0]))
    if (drawing && !onlyCharts) drawings.push(drawing)
  }
  return onlyCharts ? charts : drawings
}

/** Reads chart frames only, keeping DrawingML shape appearance and picture-fill readers out of `xlcalc/xlsx/charts`. */
export function chartFrames(part: DrawingPart, issues: DrawingReadIssue[]): ChartDrawing[] {
  return scanFrames(part, issues) as ChartDrawing[]
}

function fullDrawingAdapter(): DrawingReadAdapter {
  return {
    appearance(access, shape, properties, sourceOf) {
      const appearanceXml = { ...access, children: (node: DrawingXmlNode) => drawingChildren(access, node) }
      return readShapeAppearance(
        appearanceXml, shape ? appearanceXml.children(shape) : [], properties.filter(node => node.local === 'style'), sourceOf,
      )
    },
    picture(access, part, properties, report) {
      const fill = properties.find(node => node.local === 'blipFill')
      const picture = fill && readPictureFill(access, fill)
      const blip = picture && picture.blips[0]
      const relationship = blip ? blip.embed ?? blip.link : undefined
      const rel = part.rels.find((link) => link.id === relationship && link.kind === 'image')
      if (!rel || rel.external) {
        report(rel?.external ? 'externalImage' : 'missingPart')
        return
      }
      const crop = picture?.rectangles[0]
      const hasCrop = crop && (crop.left || crop.top || crop.right || crop.bottom)
      return {
        part: rel.target,
        ...(hasCrop ? { crop: {
          left: cropFraction(crop.left), top: cropFraction(crop.top),
          right: cropFraction(crop.right), bottom: cropFraction(crop.bottom),
        } } : {}),
      }
    },
  }
}

export function frames(part: DrawingPart, issues: DrawingReadIssue[], onlyCharts = false): Exclude<XlsxDrawing, NoteDrawing>[] {
  return onlyCharts ? chartFrames(part, issues) : scanFrames(part, issues, fullDrawingAdapter())
}

function noteDrawings(part: DrawingPart, issues: DrawingReadIssue[]): NoteDrawing[] {
  const out: NoteDrawing[] = []
  for (const [index, shape] of elements(part.xml, 'shape').entries()) {
    const client = element(shape.body ?? '', 'ClientData')
    if (!client || attributes(client.attrs).ObjectType !== 'Note') continue
    const body = client.body ?? ''
    const row = xmlNumber(element(body, 'Row')?.body)
    const col = xmlNumber(element(body, 'Column')?.body)
    const attrs = attributes(shape.attrs)
    const explicitAnchor = element(body, 'Anchor')
    const anchor = explicitAnchor ? vmlAnchor(explicitAnchor.body) : vmlStyleAnchor(decodeXml(attrs.style ?? ''))
    if (!anchor || row === undefined || col === undefined || !Number.isInteger(row) || !Number.isInteger(col) ||
        row < 0 || row >= MAX_ROWS || col < 0 || col >= MAX_COLS) {
      issues.push({ sheet: part.sheet.name, part: part.part, reason: 'invalidAnchor' })
      continue
    }
    const cell = formatAddress(row, col)
    const print = element(body, 'PrintObject')
    const visible = element(body, 'Visible')
    const hidden = visible ? /^(false|0)$/i.test(visible.body?.trim() ?? '')
      : !/visibility\s*:\s*visible\b/i.test(attrs.style ?? '')
    out.push({
      id: part.sheet.part + '#' + part.part + '#' + index, sheet: part.sheet.name, sheetKind: part.sheet.kind, kind: 'note', cell, anchor, hidden,
      printable: !print || !/^(false|0)$/i.test(print.body?.trim() ?? ''),
      ...(attrs.fillcolor ? { fill: decodeXml(attrs.fillcolor) } : {}),
      ...(attrs.strokecolor ? { stroke: decodeXml(attrs.strokecolor) } : {}),
    })
  }
  return out
}

/**
 * Reads a file's anchored drawing objects, note boxes and chart frames. Picture bytes are available through
 * `readImage`. Other DrawingML objects include their location in `readXlsxDrawingMarkup`. A note box's text is its cell's `note`.
 */
export async function readXlsxDrawings(data: Uint8Array | ArrayBuffer, opts?: ReadXlsxOptions): Promise<XlsxDrawings> {
  const pkg = await openDrawingPackage(data, opts)
  const issues: DrawingReadIssue[] = []
  const drawings: XlsxDrawing[] = []
  const parts = new Set(pkg.archive.names.map((part) => part.toLowerCase()))
  const pictures = new Set<string>()
  let contentType: Awaited<ReturnType<typeof packageContentTypes>> | undefined
  const loadAssets = async (drawing: Exclude<XlsxDrawing, NoteDrawing>): Promise<boolean> => {
    if ('part' in drawing && !parts.has(drawing.part.toLowerCase())) {
      issues.push({ sheet: drawing.sheet, part: drawing.part, reason: 'missingPart' })
      return false
    }
    if (drawing.kind === 'picture') {
      contentType ??= await packageContentTypes(pkg.archive)
      drawing.contentType = contentType(drawing.part)
      pictures.add(drawing.part.toLowerCase())
    } else if (drawing.kind === 'group') {
      const children = []
      for (const child of drawing.children) if (await loadAssets(child)) children.push(child)
      drawing.children = children
    }
    return true
  }
  for await (const part of drawingParts(pkg, issues, true)) {
    if (part.kind === 'vmlDrawing') {
      for (const drawing of noteDrawings(part, issues)) drawings.push(drawing)
      continue
    }
    for (const drawing of frames(part, issues, false)) {
      if (await loadAssets(drawing)) drawings.push(drawing)
    }
  }
  const images = new Map<string, Promise<Uint8Array | undefined>>()
  return {
    drawings, issues,
    async readImage(part) {
      const key = part.toLowerCase()
      if (!pictures.has(key)) return
      // The same image can be requested by several pages. Inflate it once against the archive's byte budget.
      let loaded = images.get(key)
      if (!loaded) {
        loaded = pkg.archive.bytes(part)
        images.set(key, loaded)
      }
      return loaded
    },
  }
}
