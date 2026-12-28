/**
 * A workbook stream with a password to open ([MS-XLS] 2.2.10): the records after FILEPASS have their data encrypted,
 * not their headers. It is decrypted whole before it is read, so the reader sees a workbook without a password.
 */
import { openRc4CryptoApi } from '../../crypto/cryptoapi'
import { PASSWORD_MESSAGE } from '../../filetype'
import { R } from './biff'

/** bytes of a block, each encrypted with a key of its own */
const BLOCK = 1024
/** records written as they are: BOF, FILEPASS, UsrExcl, FileLock, InterfaceHdr, RRDInfo, RRDHead */
const PLAIN = new Set<number>([R.BOF, R.FILEPASS, 0x0194, 0x0195, 0x00e1, 0x0196, 0x0138])

/** where the FILEPASS record is, among the workbook's global records (write protection may come before it) */
function filePass(dv: DataView): number {
  if (dv.byteLength < 4 || dv.getUint16(0, true) !== R.BOF) return -1
  for (let pos = 0; pos + 4 <= dv.byteLength; pos += 4 + dv.getUint16(pos + 2, true)) {
    const type = dv.getUint16(pos, true)
    if (type === R.FILEPASS) return pos
    if (type === R.EOF) break
  }
  return -1
}

/**
 * The stream decrypted (a copy), or as it is when it is not encrypted. `encrypted`: it took the password given.
 * Fails as `openRc4CryptoApi` does.
 */
export function decryptXls(stream: Uint8Array, password: string | undefined): { stream: Uint8Array; encrypted: boolean } {
  const dv = new DataView(stream.buffer, stream.byteOffset, stream.byteLength)
  const at = filePass(dv)
  if (at < 0) return { stream, encrypted: false }
  const length = at + 4 <= stream.length ? dv.getUint16(at + 2, true) : 0
  const end = at + 4 + length
  if (length < 4 || end > stream.length) throw new Error('The file is damaged: the description of its encryption cannot be read')
  // wEncryptionType 1 is RC4; 0 is XOR, as are the 4 bytes of a BIFF5 record, which has no type
  if (length === 4 || dv.getUint16(at + 4, true) !== 1) throw new Error(PASSWORD_MESSAGE)
  const rc4 = openRc4CryptoApi(stream.subarray(at + 6, end), password)

  const out = stream.slice()
  let block = -1
  let cipher = rc4.block(0)
  let used = 0
  // positions count from the start of the stream, headers and all: what is not encrypted takes its key bytes too
  const decrypt = (from: number, to: number) => {
    while (from < to) {
      const n = Math.floor(from / BLOCK)
      if (n !== block) {
        block = n
        cipher = rc4.block(n)
        used = 0
      }
      cipher.apply(new Uint8Array(from - n * BLOCK - used))
      const stop = Math.min(to, (n + 1) * BLOCK)
      cipher.apply(out.subarray(from, stop))
      used = stop - n * BLOCK
      from = stop
    }
  }
  for (let pos = end; pos + 4 <= out.length; ) {
    const type = dv.getUint16(pos, true)
    const next = pos + 4 + dv.getUint16(pos + 2, true)
    // a sheet's place in the stream (the first 4 bytes of BOUNDSHEET) is not encrypted
    if (!PLAIN.has(type)) decrypt(pos + (type === R.BOUNDSHEET ? 8 : 4), Math.min(next, out.length))
    pos = next
  }
  return { stream: out, encrypted: rc4.byPassword }
}
