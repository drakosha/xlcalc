/**
 * Writing a zip archive via `@oxset/ooxml/zip`: each entry deflated with a fixed timestamp (1980-01-01) so the same
 * parts give the same bytes, ASCII names, or an entry of another archive taken over as it is.
 */
import { writeZip, type ZipEntryRecord } from '@oxset/ooxml/zip'
import { XLSX_ZIP_ERROR } from './platform.js'

/** An entry of another archive as its file holds it: its local header, data and data descriptor, and its central directory record. */
export type EntryRecord = ZipEntryRecord

export function zip(files: ({ name: string; data: Uint8Array } | EntryRecord)[]): Promise<Uint8Array> {
  return writeZip(files, { ...XLSX_ZIP_ERROR, asciiOnly: true })
}
