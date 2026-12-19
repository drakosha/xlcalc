/**
 * The web platform's codecs the xlsx subpath needs, delegated to `@oxset/ooxml/zip` with `xlsx:` errors:
 * raw deflate streams (`CompressionStream`, `DecompressionStream` with `deflate-raw`, Node 20.19+ and current browsers)
 * and UTF-8 (`TextEncoder`, `TextDecoder`). The engine itself needs none of them.
 */
import {
  concatBytes,
  decodeUtf8,
  deflate as ooxmlDeflate,
  inflate as ooxmlInflate,
  utf8 as ooxmlUtf8,
  utf8Into as ooxmlUtf8Into,
  type ZipErrorOptions,
} from '@oxset/ooxml/zip'

/** Error formatting shared by `xlsx:` zip readers, writers and platform codecs. */
export const XLSX_ZIP_ERROR: ZipErrorOptions = {
  errorPrefix: 'xlsx',
  createError: (_code, message, cause) => new Error(message, cause === undefined ? undefined : { cause }),
}

export const concat = concatBytes

/** The inflated bytes of `data`, undefined when they are more than `max`; `each` sees each chunk as it is inflated. */
export const inflate = (data: Uint8Array, max: number, each?: (chunk: Uint8Array) => void): Promise<Uint8Array | undefined> =>
  ooxmlInflate(data, max, each, XLSX_ZIP_ERROR)

export const deflate = (data: Uint8Array): Promise<Uint8Array> => ooxmlDeflate(data, XLSX_ZIP_ERROR)

export const utf8 = (s: string): Uint8Array => ooxmlUtf8(s, XLSX_ZIP_ERROR)

/** Writes `s` as UTF-8 into `into` and says how much of `s` it read and how many bytes it wrote; it stops where `into` is full. */
export const utf8Into = (s: string, into: Uint8Array): { read: number; written: number } => ooxmlUtf8Into(s, into, XLSX_ZIP_ERROR)

/** UTF-8 text; malformed bytes are replaced, as XML readers of office files do. */
export const text = (b: Uint8Array): string => decodeUtf8(b, XLSX_ZIP_ERROR)
