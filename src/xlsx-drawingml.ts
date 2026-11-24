import { strict } from './strict-args.js'
import { readXlsxDrawingMarkup as read } from './xlsx/drawings/markup.js'

export type { MarkupAttribute, MarkupElement, MarkupScalar, MarkupValue } from 'ooxml-core/drawingml'
export type { XlsxDrawingMarkup, XlsxMarkupPart, XlsxMarkupRelationship, XlsxMarkupSource } from './xlsx/drawings/markup.js'
export type { DrawingReadIssue } from './xlsx/drawings/types.js'

export const readXlsxDrawingMarkup = /* @__PURE__ */ strict(read)
