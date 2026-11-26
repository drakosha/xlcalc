import type { XmlAccess } from '@oxset/ooxml/drawingml'
import { attrsOf, childrenOf, rootOf, type Placed } from '../keep/xml.js'
import { ownEntry } from '../xml/scan.js'
import { decodeXml, decodeXmlText, readText } from '../xml/text.js'

export interface DrawingXmlNode extends Placed {
  readonly ns: string
  readonly attributes: Readonly<Record<string, string>>
  readonly namespaces: ReadonlyMap<string, string>
}

export interface DrawingXml extends XmlAccess<DrawingXmlNode> {
  readonly root: DrawingXmlNode
  literalText(node: DrawingXmlNode): string | undefined
}

const prefixOf = (name: string) => name.includes(':') ? name.slice(0, name.indexOf(':')) : ''

/** Namespace scope over the existing offset scanner, used only for the opt-in drawing and chart parts. */
export function drawingXml(source: string): DrawingXml | undefined {
  const root = rootOf(source)
  if (!root) return
  const cachedChildren = new WeakMap<DrawingXmlNode, readonly DrawingXmlNode[]>()
  const bind = (node: Placed, inherited: ReadonlyMap<string, string>): DrawingXmlNode => {
    const attributes = attrsOf(source, node)
    let declarations: Map<string, string> | undefined
    for (const [name, value] of Object.entries(attributes)) {
      if (name !== 'xmlns' && !name.startsWith('xmlns:')) continue
      declarations ??= new Map(inherited)
      declarations.set(name === 'xmlns' ? '' : name.slice(6), decodeXml(value))
    }
    const namespaces = declarations ?? inherited
    return { ...node, ns: namespaces.get(prefixOf(node.qname)) ?? '', attributes, namespaces }
  }
  const body = (node: DrawingXmlNode) => node.open === node.end
    ? undefined : source.slice(node.open, source.lastIndexOf('</', node.end - 1))
  return {
    root: bind(root, new Map()),
    children(node) {
      let children = cachedChildren.get(node)
      if (!children) {
        children = childrenOf(source, node).map(child => bind(child, node.namespaces))
        cachedChildren.set(node, children)
      }
      return children
    },
    attribute(node, namespace, local) {
      if (!namespace) {
        const value = ownEntry(node.attributes, local)
        return value === undefined ? undefined : decodeXml(value)
      }
      for (const [prefix, uri] of node.namespaces) {
        if (!prefix || uri !== namespace) continue
        const value = ownEntry(node.attributes, `${prefix}:${local}`)
        if (value !== undefined) return decodeXml(value)
      }
    },
    text(node) {
      const value = body(node)
      return value === undefined ? undefined : readText(value)
    },
    literalText(node) {
      const value = body(node)
      return value === undefined ? undefined : decodeXmlText(value)
    },
  }
}
