/**
 * RC4 CryptoAPI encryption ([MS-OFFCRYPTO] 2.3.5), of .xls (and .doc and .ppt) files saved by Office XP and later:
 * the description of the encryption (EncryptionHeader, EncryptionVerifier), the check of a password against it, and
 * the cipher of each block of the file.
 *
 * The description is whatever the file's author wrote: each size is checked before it is used.
 */
import { PASSWORD_MESSAGE, PasswordError } from '../filetype'
import { concat, le32, same, utf16 } from './office'
import { Rc4 } from './rc4'
import { newHash } from './sha'

/** the password Excel encrypts with when the user set none (a protected workbook): tried before one is asked for */
const DEFAULT_PASSWORD = 'VelvetSweatshop'
const ALG_RC4 = 0x6801
const ALG_SHA1 = 0x8004

export interface Rc4Encryption {
  /** the cipher of a block, from the start of its key stream */
  block(n: number): Rc4
  /** it took the password given: what is written has none */
  byPassword: boolean
}

const damaged = () => new Error('The file is damaged: the description of its encryption cannot be read')

/**
 * `info`: the description, from its version on. Fails with a `PasswordError` when a password would open the file but
 * none was given, or another one; with an ordinary error for an encryption not read here (so none is asked for).
 */
export function openRc4CryptoApi(info: Uint8Array, password: string | undefined): Rc4Encryption {
  if (info.length < 12) throw damaged()
  const dv = new DataView(info.buffer, info.byteOffset, info.byteLength)
  const major = dv.getUint16(0, true)
  if (major < 2 || major > 4 || dv.getUint16(2, true) !== 2) throw new Error(PASSWORD_MESSAGE)
  // EncryptionHeader: 32 bytes and the provider's name, then the EncryptionVerifier: salt size, salt, verifier, hash size, hash
  const headerSize = dv.getUint32(8, true)
  const at = 12 + headerSize
  if (headerSize < 32 || at + 60 > info.length) throw damaged()
  const algId = dv.getUint32(20, true)
  const hashId = dv.getUint32(24, true)
  // (0: what the flags say, which for this version is RC4 and SHA-1)
  if ((algId && algId !== ALG_RC4) || (hashId && hashId !== ALG_SHA1)) throw new Error(PASSWORD_MESSAGE)
  const keyBits = dv.getUint32(28, true) || 40
  if (keyBits < 40 || keyBits > 128 || keyBits % 8) throw damaged()
  if (dv.getUint32(at, true) !== 16 || dv.getUint32(at + 36, true) !== 20) throw damaged()
  const salt = info.subarray(at + 4, at + 20)

  const open = (pw: string): ((n: number) => Rc4) | null => {
    const h0 = newHash('SHA1').update(concat(salt, utf16(pw))).digest()
    const block = (n: number) => {
      const key = newHash('SHA1').update(concat(h0, le32(new Uint8Array(4), n))).digest().subarray(0, keyBits / 8)
      // a 40-bit key is 16 bytes to RC4, the rest zeros (2.3.5.2)
      return new Rc4(keyBits === 40 ? concat(key, new Uint8Array(11)) : key)
    }
    // one key stream over the verifier and then its hash
    const cipher = block(0)
    const verifier = cipher.apply(info.slice(at + 20, at + 36))
    const hash = cipher.apply(info.slice(at + 40, at + 60))
    return same(newHash('SHA1').update(verifier).digest(), hash) ? block : null
  }

  const unasked = open(DEFAULT_PASSWORD)
  if (unasked) return { block: unasked, byPassword: false }
  if (password === undefined) throw new PasswordError('password-required')
  const block = open(password)
  if (!block) throw new PasswordError('wrong-password')
  return { block, byPassword: true }
}
