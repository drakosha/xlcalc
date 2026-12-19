/**
 * Reading a zip archive (an OPC package) via `@oxset/ooxml/zip`: stored or deflated entries, case-insensitive part
 * names, CRC-32 checks, overlap and duplicate guards, and inflation limits (`ReadXlsxOptions.limits`).
 */
import {
  crc32,
  DEFAULT_ENTRY_BYTES,
  DEFAULT_TOTAL_BYTES,
  openZip,
  readZipEntries,
  ZIP_CENTRAL_SIGNATURE,
  ZIP_EOCD_SIGNATURE,
  ZIP_LOCAL_SIGNATURE,
} from '@oxset/ooxml/zip'
import type { XlsxLimits } from '../types.js'
import { xmlText } from '../xml/text.js'
import { text, XLSX_ZIP_ERROR } from './platform.js'

export interface Archive {
  /** The entries' names, in the archive's order. */
  readonly names: readonly string[]
  /** The bytes of an entry by name in any case; undefined when there is none. */
  bytes(name: string): Promise<Uint8Array | undefined>
  /** The text of an entry as XML reads it (`xmlText`), undefined when there is none. */
  text(name: string): Promise<string | undefined>
  /** Whether an entry whose text was read began with a UTF-8 byte order mark, which the text leaves out. */
  marked(name: string): boolean
}

/** An entry of the central directory. */
export interface Entry {
  name: string
  flags: number
  method: number
  crc: number
  csize: number
  usize: number
  offset: number
  /** Where its central directory record lies. */
  central: [number, number]
}

/** The signatures of a zip's records, which the writer writes: the end of the central directory, an entry of it, a local header. */
export const EOCD = ZIP_EOCD_SIGNATURE
export const CENTRAL = ZIP_CENTRAL_SIGNATURE
export const LOCAL = ZIP_LOCAL_SIGNATURE

/**
 * The bounds of a file once inflated by default: 512 MiB a part (about what a JavaScript string holds) and 1 GiB the
 * parts read together. The ratio of a part over 16 MiB to its size in the file is bounded only when `limits.ratio` asks:
 * the writer's own PivotTable records inflate some 280 times.
 */
export const ENTRY_BYTES = DEFAULT_ENTRY_BYTES
export const TOTAL_BYTES = DEFAULT_TOTAL_BYTES

export { crc32 }

/** The entries the central directory lists, in its order. */
export function entries(bytes: Uint8Array): Entry[] {
  return readZipEntries(bytes, XLSX_ZIP_ERROR).map((e) => ({
    name: e.name,
    flags: e.flags,
    method: e.method,
    crc: e.crc,
    csize: e.compressedSize,
    usize: e.uncompressedSize,
    offset: e.localOffset,
    central: [e.directoryRange[0], e.directoryRange[1]],
  }))
}

export function openArchive(bytes: Uint8Array, limits: XlsxLimits = {}, budget = { spent: 0 }): Archive {
  return openZip(bytes, {
    ...XLSX_ZIP_ERROR,
    ...limits,
    budget,
    decodeText: (data, name) => xmlText(text(data), name),
  })
}
