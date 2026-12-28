/**
 * A Word document with a password to open ([MS-DOC] 2.2.6): its text, tables and pictures are in three encrypted
 * streams. They are decrypted before the document is read, so the reader sees one without a password.
 */
import { openRc4CryptoApi } from '../../crypto/cryptoapi'
import { PASSWORD_MESSAGE } from '../../filetype'
import type { Cfb } from '../cfb'

/** bytes of a block, each encrypted with a key of its own */
const BLOCK = 512
/** bytes at the start of WordDocument written as they are */
const PLAIN = 68
/** flags of the FIB (at 0x0A) */
const ENCRYPTED = 0x0100
const TABLE_1 = 0x0200
const OBFUSCATED = 0x8000

/**
 * Puts the streams decrypted in place of the encrypted ones; a document that is not encrypted stays as it is.
 * True when it took the password given. Fails as `openRc4CryptoApi` does.
 */
export function decryptDoc(cfb: Cfb, password: string | undefined): boolean {
  const wd = cfb.stream('WordDocument')
  // (a cut-short or older document: its reader says so)
  if (!wd || wd.length < PLAIN) return false
  const fib = new DataView(wd.buffer, wd.byteOffset, PLAIN)
  const flags = fib.getUint16(0x0a, true)
  if (fib.getUint16(0, true) !== 0xa5ec || fib.getUint16(2, true) < 0xc0 || !(flags & ENCRYPTED)) return false
  // XOR obfuscation
  if (flags & OBFUSCATED) throw new Error(PASSWORD_MESSAGE)
  const tableName = flags & TABLE_1 ? '1Table' : '0Table'
  const table = cfb.stream(tableName)
  if (!table) throw new Error(`Word document is damaged (no ${tableName} stream)`)
  // the description of the encryption is at the start of the table stream
  const rc4 = openRc4CryptoApi(table, password)

  const decrypt = (data: Uint8Array) => {
    for (let at = 0; at < data.length; at += BLOCK) rc4.block(at / BLOCK).apply(data.subarray(at, at + BLOCK))
    return data
  }
  const head = wd.slice(0, PLAIN)
  decrypt(wd).set(head)
  fib.setUint16(0x0a, flags & ~ENCRYPTED, true)
  cfb.replace('WordDocument', wd)
  // (the description is garbled by this, but nothing refers to it any more)
  cfb.replace(tableName, decrypt(table))
  const data = cfb.stream('Data')
  if (data) cfb.replace('Data', decrypt(data))
  return rc4.byPassword
}
