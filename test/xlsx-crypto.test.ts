/**
 * `xlcalc/xlsx/crypto`: a workbook encrypted with a password and read back through the shared `@oxset/ooxml/crypto`,
 * .xlsx written by `writeXlsx`, .xlsm and .xlsb Excel for Windows saved, with ASCII and UTF-16 passwords (Cyrillic and
 * an emoji); refusals of a wrong password, of changed bytes, of invalid containers, of the limits, and of input of the
 * wrong shape.
 */
import { readFile } from 'node:fs/promises'
import { CryptoError as SharedCryptoError } from '@oxset/ooxml/crypto'
import { openCompound } from '@oxset/ooxml/cfb'
import { describe, expect, it } from 'vitest'
import { compute, InputError } from '../src/index.js'
import { readXlsb } from '../src/xlsb.js'
import { CryptoError, decryptWorkbook, encryptWorkbook, inspectWorkbookEncryption, isEncryptedWorkbook, readEncryptedXlsb, readEncryptedXlsx } from '../src/xlsx-crypto.js'
import { readXlsx, writeXlsx } from '../src/xlsx.js'

/** Few rounds of the password's key, so that the tests are quick; Excel's 100,000 are the default. */
const FAST = { spinCount: 1000 } as const
const UNICODE = 'Пароль 🔐 ключ'

const book = { sheets: [{ name: 'Лист', cells: { A1: { value: 2 }, A2: { formula: 'A1*21' }, B1: { value: 'текст' } } }] }
const plain = async () => (await writeXlsx({ book, result: compute(book) })).data

/** The code of the `CryptoError` a promise is rejected with. */
async function refusal(p: Promise<unknown>): Promise<string> {
  const e = await p.then(() => undefined, (error: unknown) => error)
  expect(e).toBeInstanceOf(CryptoError)
  return (e as CryptoError).code
}

/** The encrypted file with one byte of its encrypted package changed, in its second sector. */
function tampered(encrypted: Uint8Array): Uint8Array {
  const stream = openCompound(encrypted).stream('EncryptedPackage')!
  const probe = stream.subarray(1024, 1088)
  const at = Buffer.from(encrypted).indexOf(Buffer.from(probe))
  expect(at).toBeGreaterThan(0)
  const copy = encrypted.slice()
  copy[at + 7] ^= 0x5a
  return copy
}

describe('xlcalc/xlsx/crypto', () => {
  it('an xlsx encrypted with a password reads back as the file it was, its encryption read without the password', async () => {
    const data = await plain()
    const encrypted = await encryptWorkbook(data, { password: 'secret', ...FAST })
    expect(isEncryptedWorkbook(encrypted)).toBe(true)
    expect(isEncryptedWorkbook(data)).toBe(false)
    expect(isEncryptedWorkbook(new Uint8Array(0))).toBe(false)
    expect(inspectWorkbookEncryption(encrypted)).toEqual({ scheme: 'agile', versionMajor: 4, versionMinor: 4, cipherAlgorithm: 'AES', cipherChaining: 'CBC', keyBits: 256, hashAlgorithm: 'SHA512', spinCount: 1000 })
    expect(await decryptWorkbook(encrypted, { password: 'secret' })).toEqual(data)
    const read = await readEncryptedXlsx(encrypted, 'secret')
    expect(read).toEqual(await readXlsx(data))
    expect(read.book.sheets[0].cells).toEqual(book.sheets[0].cells)
    expect(read.cached.sheets[0].cells.A2.value).toBe(42)
    // the reader's options pass to readXlsx, decryption's are taken off before it
    expect(await readEncryptedXlsx(encrypted.buffer as ArrayBuffer, 'secret', { limits: { entryBytes: 1 << 24 }, cryptoLimits: { maxPackageBytes: 1 << 20 }, skipIntegrityCheck: false })).toEqual(read)
  })

  it('a UTF-16 password (Cyrillic and an emoji), AES-128 with SHA-256, from an ArrayBuffer', async () => {
    const data = await plain()
    const encrypted = await encryptWorkbook(data.slice().buffer, { password: UNICODE, keyBits: 128, hashAlgorithm: 'SHA256', ...FAST })
    expect(inspectWorkbookEncryption(encrypted.slice().buffer)).toMatchObject({ scheme: 'agile', keyBits: 128, hashAlgorithm: 'SHA256' })
    expect((await readEncryptedXlsx(encrypted, UNICODE)).book.sheets[0].cells).toEqual(book.sheets[0].cells)
    expect(await refusal(readEncryptedXlsx(encrypted, 'Пароль 🔓 ключ'))).toBe('WRONG_PASSWORD')
  })

  it('an xlsm Excel saved, encrypted, reads back as readXlsx reads it unencrypted', async () => {
    const data = new Uint8Array(await readFile(new URL('./excel/print-formats/print.xlsm', import.meta.url)))
    const encrypted = await encryptWorkbook(data, { password: 'macro-password', ...FAST })
    expect(isEncryptedWorkbook(encrypted)).toBe(true)
    expect(await decryptWorkbook(encrypted, { password: 'macro-password' })).toEqual(data)
    const read = await readEncryptedXlsx(encrypted, 'macro-password')
    expect(read).toEqual(await readXlsx(data))
  })

  it('an xlsb Excel saved, encrypted, reads back as readXlsb reads it unencrypted', async () => {
    const data = new Uint8Array(await readFile(new URL('./excel/win/xlsb-read/array-convert.xlsb', import.meta.url)))
    const encrypted = await encryptWorkbook(data, { password: UNICODE, ...FAST })
    expect(isEncryptedWorkbook(encrypted)).toBe(true)
    expect(await decryptWorkbook(encrypted, { password: UNICODE })).toEqual(data)
    const read = await readEncryptedXlsb(encrypted, UNICODE)
    expect(read).toEqual(await readXlsb(data))
    expect(Object.keys(read.book.sheets[0].cells).length).toBeGreaterThan(0)
    expect(await refusal(readEncryptedXlsb(encrypted, 'wrong'))).toBe('WRONG_PASSWORD')
  })

  it('refuses a wrong password, a changed byte, an invalid container, and a file over the limits, by the shared CryptoError and its code', async () => {
    const data = await plain()
    const encrypted = await encryptWorkbook(data, { password: 'secret', ...FAST })
    expect(CryptoError).toBe(SharedCryptoError)
    expect(await refusal(decryptWorkbook(encrypted, { password: 'Secret' }))).toBe('WRONG_PASSWORD')
    expect(await refusal(readEncryptedXlsx(encrypted, ''))).toBe('WRONG_PASSWORD')
    const changed = tampered(encrypted)
    expect(await refusal(decryptWorkbook(changed, { password: 'secret' }))).toBe('INTEGRITY_FAILED')
    expect(await refusal(readEncryptedXlsx(changed, 'secret'))).toBe('INTEGRITY_FAILED')
    expect((await decryptWorkbook(changed, { password: 'secret', skipIntegrityCheck: true })).length).toBe(data.length)
    expect(await refusal(readEncryptedXlsx(data, 'secret'))).toBe('INVALID_CONTAINER')
    expect(await refusal(decryptWorkbook(new Uint8Array(16), { password: 'secret' }))).toBe('INVALID_CONTAINER')
    expect(() => inspectWorkbookEncryption(data)).toThrow(CryptoError)
    expect(await refusal(readEncryptedXlsx(encrypted, 'secret', { cryptoLimits: { maxPackageBytes: 64 } }))).toBe('LIMIT_EXCEEDED')
    expect(await refusal(decryptWorkbook(encrypted, { password: 'secret', limits: { maxSpinCount: 999 } }))).toBe('LIMIT_EXCEEDED')
    expect(await refusal(decryptWorkbook(encrypted, { password: 'secret', limits: { maxSpinCount: 0 } }))).toBe('LIMIT_EXCEEDED')
    expect(await refusal(encryptWorkbook(data, { password: 'x', keyBits: 192 as never }))).toBe('UNSUPPORTED_ENCRYPTION')
  })

  it('refuses input of the wrong shape with InputError', async () => {
    const data = await plain()
    const encrypted = await encryptWorkbook(data, { password: 'secret', ...FAST })
    expect(() => isEncryptedWorkbook('book.xlsx' as never)).toThrow(InputError)
    expect(() => inspectWorkbookEncryption('book.xlsx' as never)).toThrow(InputError)
    await expect(encryptWorkbook(encrypted, { password: 'x' })).rejects.toThrow(new InputError('data', 'the workbook is password-protected already'))
    await expect(encryptWorkbook(new Uint8Array(8), { password: 'x' })).rejects.toThrow(new InputError('data', 'expected the bytes of an .xlsx, .xlsm or .xlsb file'))
    await expect(encryptWorkbook(data, { password: 1 } as never)).rejects.toThrow(new InputError('options.password', 'expected a string, got number 1'))
    await expect(encryptWorkbook(data, { password: 'x', keySize: 128 } as never)).rejects.toThrow('options: unknown field "keySize" (expected password, scheme, keyBits, hashAlgorithm, spinCount)')
    await expect(decryptWorkbook(encrypted, 'secret' as never)).rejects.toThrow(InputError)
    await expect(decryptWorkbook(encrypted, { password: 'secret', limits: { maxPackageBytes: 0 } })).rejects.toThrow(new InputError('options.limits.maxPackageBytes', 'expected an integer from 1 to 9007199254740991, got number 0'))
    await expect(decryptWorkbook(encrypted, { password: 'secret', limits: { maxSpinCount: -1 } })).rejects.toThrow(new InputError('options.limits.maxSpinCount', 'expected an integer from 0 to 9007199254740991, got number -1'))
    await expect(readEncryptedXlsx(encrypted, undefined as never)).rejects.toThrow(new InputError('password', 'expected a string, got undefined'))
    await expect(readEncryptedXlsb(encrypted, 'secret', { password: 'secret' } as never)).rejects.toThrow('opts: unknown field "password" (expected locale, limits, cryptoLimits, skipIntegrityCheck)')
    await expect(readEncryptedXlsx(encrypted, 'secret', { skipIntegrityCheck: 'yes' } as never)).rejects.toThrow(new InputError('opts.skipIntegrityCheck', 'expected a boolean, got the string "yes"'))
    await expect(readEncryptedXlsx(encrypted, 'secret', { cryptoLimits: { maxSpins: 1 } } as never)).rejects.toThrow('opts.cryptoLimits: unknown field "maxSpins" (expected maxPackageBytes, maxSpinCount)')
  })
})
