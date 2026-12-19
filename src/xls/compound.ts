/** Thin XLS wrapper over `@oxset/ooxml/cfb` that requires a non-empty root Workbook stream ([MS-CFB], sections 2.2–2.6). */
import { CfbError, hasCompoundSignature, openCompound as openCfb } from '@oxset/ooxml/cfb'
import { InputError } from '../input-error.js'
import type { XlsxLimits } from '../xlsx/types.js'

const LIMIT_ERROR = /^cfb: ([\s\S]+) stream exceeds (\d+) bytes \(limits\.(entryBytes|totalBytes)\)$/

export class CompoundLayoutError extends Error {}

export interface Compound {
  workbook: Uint8Array
  stream(storage: string, name: string): Uint8Array | undefined
}

function translateCfbError<T>(read: () => T): T {
  try {
    return read()
  } catch (error) {
    if (!(error instanceof CfbError)) throw error
    if (error.code === 'INVALID_SIGNATURE') {
      throw new InputError('data', 'expected an Excel 97–2003 .xls compound file')
    }
    if (error.code === 'LIMIT_EXCEEDED') {
      const match = LIMIT_ERROR.exec(error.message)
      if (match) {
        const [, rawName, limit, kind] = match
        const upper = rawName.toUpperCase()
        const name = upper === 'WORKBOOK' ? 'Workbook' : upper
        const message = kind === 'entryBytes'
          ? `xls: ${name} stream exceeds ${limit} bytes (limits.entryBytes)`
          : `xls: ${name} stream exceeds the ${limit} byte total (limits.totalBytes)`
        throw new Error(message)
      }
      throw new Error(error.message.replace(/^cfb:/, 'xls:'))
    }
    const detail = error.message.replace(/^cfb:\s*(?:invalid compound file:\s*)?/, '')
    throw new CompoundLayoutError(`xls: invalid compound file: ${detail}`)
  }
}

export function openCompound(bytes: Uint8Array, limits: XlsxLimits): Compound {
  if (!hasCompoundSignature(bytes)) throw new InputError('data', 'expected an Excel 97–2003 .xls compound file')
  const archive = translateCfbError(() => openCfb(bytes, {
    entryBytes: limits.entryBytes,
    totalBytes: limits.totalBytes,
  }))
  const workbook = translateCfbError(() => archive.stream(['WORKBOOK']) ?? archive.stream(['BOOK']))
  if (workbook === undefined) {
    if (archive.has(['ENCRYPTEDPACKAGE'])) throw new InputError('data', 'password-protected Excel workbook')
    throw new InputError('data', 'the compound file has no Excel Workbook stream')
  }
  if (workbook.length === 0) throw new CompoundLayoutError('xls: invalid compound file: empty Workbook stream')
  return {
    workbook,
    stream(storage, name) {
      return translateCfbError(() => archive.stream(storage ? [storage, name] : [name]))
    },
  }
}
