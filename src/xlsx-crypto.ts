/**
 * The `./xlsx/crypto` subpath: password-protected workbooks, as Excel saves them with "Encrypt with Password"
 * ([MS-OFFCRYPTO], Agile encryption, and Standard encryption to read), through the shared `@oxset/ooxml/crypto`.
 * Encryption wraps the bytes of a ZIP package in an OLE compound file, so the same calls serve .xlsx, .xlsm and .xlsb:
 * `encryptWorkbook` takes the bytes `writeXlsx` or `writeKept` gives, `decryptWorkbook` gives the bytes back for any
 * reader, and `readEncryptedXlsx` and `readEncryptedXlsb` read a protected file in one call. The other entry points take
 * none of this code: a host that never opens protected files does not bundle it. Each refuses options it does not take
 * (`strict-args.ts`); a wrong password, a damaged file and a file over the limits are refused by `CryptoError`.
 */
import { decryptOoxml, encryptOoxml, inspectEncryption, isEncryptedOoxml, type DecryptLimits, type DecryptOptions, type EncryptOptions, type EncryptionSummary } from '@oxset/ooxml/crypto'
import { InputError } from './input-error.js'
import { checkBoolean, checkNumber, checkString, object, onlyKeys, onlyOptions } from './input/basic.js'
import { strict } from './strict-args.js'
import { readXlsb as readBinary } from './xlsb/read.js'
import { fileBytes, readXlsx as readXml } from './xlsx/read/book.js'
import type { ReadXlsxOptions, XlsxRead } from './xlsx/types.js'

export {
  /** The refusal of `@oxset/ooxml/crypto`: its `code` says why (`CryptoErrorCode`), as `WRONG_PASSWORD` for a wrong password. */
  CryptoError,
  /** Why a protected file was refused: `WRONG_PASSWORD`, `INTEGRITY_FAILED` (its bytes were changed), `UNSUPPORTED_ENCRYPTION`, `INVALID_CONTAINER` or `LIMIT_EXCEEDED`. */
  type CryptoErrorCode,
  /** How large a protected file may be once decrypted, and how many rounds its password's key may take to derive. */
  type DecryptLimits,
  /** The password of a protected file, the limits, and whether to skip the check that its bytes were not changed. */
  type DecryptOptions,
  /** The password a file is encrypted with, and the key, hash and number of rounds of Agile encryption. */
  type EncryptOptions,
  /** The kind of encryption of a file: `agile` (Excel 2010 and later), or `standard` (Excel 2007), which is read only. */
  type EncryptionScheme,
  /** How a protected file is encrypted, read without its password: the scheme, cipher, key, hash and number of rounds. */
  type EncryptionSummary,
} from '@oxset/ooxml/crypto'

/** The signature of a ZIP package, the bytes an .xlsx, .xlsm or .xlsb file begins with. */
const isZip = (bytes: Uint8Array) => bytes[0] === 0x50 && bytes[1] === 0x4b

const LIMITS = ['maxPackageBytes', 'maxSpinCount'] as const

/** Decryption's limits: whole numbers (`maxPackageBytes` at least 1, `maxSpinCount` at least 0). */
function cryptoLimits(v: unknown, path: string): DecryptLimits {
  const o = object(v, path, 'limits such as { maxPackageBytes: 67108864 }')
  onlyKeys(o, path, LIMITS)
  if (o.maxPackageBytes !== undefined) checkNumber(o.maxPackageBytes, `${path}.maxPackageBytes`, 1, Number.MAX_SAFE_INTEGER, true)
  if (o.maxSpinCount !== undefined) checkNumber(o.maxSpinCount, `${path}.maxSpinCount`, 0, Number.MAX_SAFE_INTEGER, true)
  return o as DecryptLimits
}

/** `decryptWorkbook`'s options: the password, and the limits and the integrity check as `@oxset/ooxml/crypto` takes them. */
function decryptOptions(v: unknown, path: string): DecryptOptions {
  const o = object(v, path, "options such as { password: 'secret' }")
  onlyKeys(o, path, ['password', 'limits', 'skipIntegrityCheck'])
  checkString(o.password, `${path}.password`)
  if (o.limits !== undefined) cryptoLimits(o.limits, `${path}.limits`)
  if (o.skipIntegrityCheck !== undefined) checkBoolean(o.skipIntegrityCheck, `${path}.skipIntegrityCheck`)
  return o as unknown as DecryptOptions
}

/** Whether the bytes are a password-protected workbook (or another password-protected Office file): an OLE compound file with encrypted contents. Reads no password and decrypts nothing. */
export const isEncryptedWorkbook = /* @__PURE__ */ strict(function isEncryptedWorkbook(data: Uint8Array | ArrayBuffer): boolean {
  return isEncryptedOoxml(fileBytes(data))
})

/** How a password-protected workbook is encrypted, read without its password: the scheme, the cipher, the key's length, the hash and the number of rounds. */
export const inspectWorkbookEncryption = /* @__PURE__ */ strict(function inspectWorkbookEncryption(data: Uint8Array | ArrayBuffer, limits?: DecryptLimits): EncryptionSummary {
  const bytes = fileBytes(data)
  return inspectEncryption(bytes, limits === undefined ? undefined : cryptoLimits(limits, 'limits'))
})

/**
 * The bytes of the ZIP package a password-protected workbook holds: an .xlsx, .xlsm or .xlsb file as it was before it
 * was encrypted, for `readXlsx`, `readXlsb`, `openKept` or any other reader. A wrong password is refused by `CryptoError`
 * with the code `WRONG_PASSWORD`, changed bytes by `INTEGRITY_FAILED`.
 */
export const decryptWorkbook = /* @__PURE__ */ strict(async function decryptWorkbook(data: Uint8Array | ArrayBuffer, options: DecryptOptions): Promise<Uint8Array> {
  const bytes = fileBytes(data)
  return decryptOoxml(bytes, decryptOptions(options, 'options'))
})

/**
 * The bytes of an .xlsx, .xlsm or .xlsb file encrypted with a password, as Excel's "Encrypt with Password" saves them
 * (Agile encryption, AES-256 and SHA-512 by default): the file `writeXlsx` or `writeKept` gave, which Excel then opens
 * only with the password.
 */
export const encryptWorkbook = /* @__PURE__ */ strict(async function encryptWorkbook(data: Uint8Array | ArrayBuffer, options: EncryptOptions): Promise<Uint8Array> {
  const bytes = fileBytes(data)
  if (!isZip(bytes)) throw new InputError('data', isEncryptedOoxml(bytes) ? 'the workbook is password-protected already' : 'expected the bytes of an .xlsx, .xlsm or .xlsb file')
  const o = object(options, 'options', "options such as { password: 'secret' }")
  onlyKeys(o, 'options', ['password', 'scheme', 'keyBits', 'hashAlgorithm', 'spinCount'])
  checkString(o.password, 'options.password')
  return encryptOoxml(bytes, o as unknown as EncryptOptions)
})

/** The options of `readEncryptedXlsx` and `readEncryptedXlsb`: the reader's, and the limits and the integrity check of decryption. */
type EncryptedReadOptions = ReadXlsxOptions & { cryptoLimits?: DecryptLimits; skipIntegrityCheck?: boolean }

/** The package of a protected file and the reader's own options. */
async function decrypted(data: unknown, given: unknown, opts: unknown): Promise<{ bytes: Uint8Array; read: ReadXlsxOptions | undefined }> {
  const bytes = fileBytes(data)
  const password = checkString(given, 'password')
  if (opts === undefined) return { bytes: await decryptOoxml(bytes, { password }), read: undefined }
  const o = object(opts, 'opts', "options such as { locale: 'ru-RU' }")
  onlyOptions(o, 'opts', ['locale', 'limits', 'cryptoLimits', 'skipIntegrityCheck'])
  const { cryptoLimits: limits, skipIntegrityCheck, ...read } = o as EncryptedReadOptions
  if (skipIntegrityCheck !== undefined) checkBoolean(skipIntegrityCheck, 'opts.skipIntegrityCheck')
  const options: DecryptOptions = { password, ...(limits === undefined ? {} : { limits: cryptoLimits(limits, 'opts.cryptoLimits') }), ...(skipIntegrityCheck === undefined ? {} : { skipIntegrityCheck }) }
  return { bytes: await decryptOoxml(bytes, options), read }
}

/**
 * Reads a password-protected .xlsx or .xlsm file as `readXlsx` reads an unprotected one: the workbook, the values Excel
 * stored, and what the workbook could not hold. `opts` takes `readXlsx`'s options, `cryptoLimits` for decryption, and
 * `skipIntegrityCheck`. A wrong password is refused by `CryptoError` with the code `WRONG_PASSWORD`.
 */
export const readEncryptedXlsx = /* @__PURE__ */ strict(async function readEncryptedXlsx(data: Uint8Array | ArrayBuffer, password: string, opts?: ReadXlsxOptions & { cryptoLimits?: DecryptLimits; skipIntegrityCheck?: boolean }): Promise<XlsxRead> {
  const { bytes, read } = await decrypted(data, password, opts)
  return readXml(bytes, read)
})

/**
 * Reads a password-protected .xlsb file as `readXlsb` reads an unprotected one. `opts` takes `readXlsb`'s options,
 * `cryptoLimits` for decryption, and `skipIntegrityCheck`. A wrong password is refused by `CryptoError` with the code
 * `WRONG_PASSWORD`.
 */
export const readEncryptedXlsb = /* @__PURE__ */ strict(async function readEncryptedXlsb(data: Uint8Array | ArrayBuffer, password: string, opts?: ReadXlsxOptions & { cryptoLimits?: DecryptLimits; skipIntegrityCheck?: boolean }): Promise<XlsxRead> {
  const { bytes, read } = await decrypted(data, password, opts)
  return readBinary(bytes, read)
})
