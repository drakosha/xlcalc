import { strict } from './strict-args.js'
import { readXlsxDrawingMarkup as read } from './xlsx/drawings/markup.js'

export type { MarkupAttribute, MarkupElement, MarkupScalar, MarkupValue } from '@oxset/ooxml/drawingml'
export type { XlsxDrawingMarkup, XlsxMarkupPart, XlsxMarkupRelationship } from './xlsx/drawings/markup.js'
export type { DrawingReadIssue, XlsxMarkupSource } from './xlsx/drawings/types.js'

export const readXlsxDrawingMarkup = /* @__PURE__ */ strict(read)
