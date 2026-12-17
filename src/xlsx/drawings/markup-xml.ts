import type { MarkupLexicalAttribute, MarkupXmlAccess } from '@oxset/ooxml/drawingml'
import { decodeXml, decodeXmlText } from '../xml/text.js'
import type { DrawingXml, DrawingXmlNode } from './xml.js'

const XML = 'http://www.w3.org/XML/1998/namespace'
const XMLNS = 'http://www.w3.org/2000/xmlns/'

function attribute(node: DrawingXmlNode, name: string, value: string): MarkupLexicalAttribute {
  if (name === 'xmlns') return { ns: XMLNS, local: name, value: decodeXml(value) }
  const delimiter = name.indexOf(':')
  const prefix = delimiter < 0 ? '' : name.slice(0, delimiter)
  const local = name.slice(delimiter + 1)
  const ns = prefix === 'xmlns' ? XMLNS : prefix === 'xml' ? XML : prefix ? node.namespaces.get(prefix) ?? '' : ''
  return { ns, local, value: decodeXml(value) }
}

/** Read ordered character data from the gaps between the scanner's element offsets. */
export function markupXml(source: string, xml: DrawingXml): MarkupXmlAccess<DrawingXmlNode> {
  const text = (start: number, end: number) => decodeXmlText(source.slice(start, end)
    .replace(/<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>/g, markup => markup.startsWith('<?') ? '' : markup))
  return {
    name: node => node,
    attributes: node => Object.entries(node.attributes).map(([name, value]) => attribute(node, name, value)),
    content(node) {
      if (node.open === node.end) return []
      const content: (string | DrawingXmlNode)[] = []
      let position = node.open
      for (const child of xml.children(node)) {
        const before = text(position, child.start)
        if (before) content.push(before)
        content.push(child)
        position = child.end
      }
      const end = source.lastIndexOf('</', node.end - 1)
      const tail = text(position, end)
      if (tail) content.push(tail)
      return content
    },
  }
}
