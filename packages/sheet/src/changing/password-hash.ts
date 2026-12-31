import { Schema } from 'effect'
import { attribute, element, readXml, writeXml } from '@office/ooxml'
import { KeptXml } from '@office/core'

const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/',
  turns = 100_000
function toBase64(bytes: Uint8Array): string {
  let out = ''
  for (let i = 0; i < bytes.length; i += 3) {
    const a = bytes[i] ?? 0,
      b = bytes[i + 1],
      c = bytes[i + 2],
      all = (a << 16) | ((b ?? 0) << 8) | (c ?? 0)
    out += `${letters[all >> 18] ?? ''}${letters[(all >> 12) & 63] ?? ''}${b === undefined ? '=' : (letters[(all >> 6) & 63] ?? '')}${c === undefined ? '=' : (letters[all & 63] ?? '')}`
  }
  return out
}
function fromBase64(text: string): Uint8Array {
  const out: number[] = []
  let held = 0,
    size = 0
  for (const letter of text.replace(/[^A-Za-z0-9+/]/g, '')) {
    held = ((held << 6) | letters.indexOf(letter)) & 0xffffff
    size += 6
    if (size >= 8) {
      size -= 8
      out.push((held >> size) & 255)
    }
  }
  return Uint8Array.from(out)
}
function root(n: bigint, power: 2n | 3n): bigint {
  let low = 0n,
    high = 1n << 72n
  while (low < high) {
    const middle = (low + high + 1n) >> 1n
    if ((power === 2n ? middle * middle : middle * middle * middle) <= n) low = middle
    else high = middle - 1n
  }
  return low
}
function primes(count: number): readonly bigint[] {
  const found: bigint[] = []
  for (let n = 2n; found.length < count; n++) if (found.every((p) => n % p !== 0n)) found.push(n)
  return found
}
const halves = (values: readonly bigint[]): Int32Array =>
  Int32Array.from(values.flatMap((v) => [Number((v >> 32n) & 0xffffffffn) | 0, Number(v & 0xffffffffn) | 0]))

export class Sha512 {
  readonly #keys = halves(primes(80).map((p) => root(p << 192n, 3n) & 0xffffffffffffffffn))
  readonly #start = halves(primes(8).map((p) => root(p << 128n, 2n) & 0xffffffffffffffffn))
  readonly #words = new Int32Array(160)
  readonly digest = (message: Uint8Array): Uint8Array => {
    const size = Math.ceil((message.length + 17) / 128) * 128,
      padded = new Uint8Array(size),
      view = new DataView(padded.buffer),
      state = Int32Array.from(this.#start)
    padded.set(message)
    padded[message.length] = 0x80
    view.setUint32(size - 4, message.length * 8)
    for (let at = 0; at < size; at += 128) this.#block(view, at, state)
    const out = new Uint8Array(64),
      result = new DataView(out.buffer)
    for (const [i, word] of state.entries()) result.setInt32(i * 4, word)
    return out
  }
  #block(view: DataView, from: number, state: Int32Array): void {
    const w = this.#words,
      k = this.#keys,
      v = Int32Array.from(state)
    for (let i = 0; i < 32; i++) w[i] = view.getInt32(from + i * 4)
    for (let i = 32; i < 160; i += 2) {
      const ah = w[i - 30] ?? 0,
        al = w[i - 29] ?? 0,
        bh = w[i - 4] ?? 0,
        bl = w[i - 3] ?? 0
      const s0h = ((ah >>> 1) | (al << 31)) ^ ((ah >>> 8) | (al << 24)) ^ (ah >>> 7),
        s0l = ((al >>> 1) | (ah << 31)) ^ ((al >>> 8) | (ah << 24)) ^ ((al >>> 7) | (ah << 25))
      const s1h = ((bh >>> 19) | (bl << 13)) ^ ((bl >>> 29) | (bh << 3)) ^ (bh >>> 6),
        s1l = ((bl >>> 19) | (bh << 13)) ^ ((bh >>> 29) | (bl << 3)) ^ ((bl >>> 6) | (bh << 26))
      const low = (s0l >>> 0) + (s1l >>> 0) + ((w[i - 31] ?? 0) >>> 0) + ((w[i - 13] ?? 0) >>> 0)
      w[i + 1] = low | 0
      w[i] = (s0h + s1h + (w[i - 32] ?? 0) + (w[i - 14] ?? 0) + Math.floor(low / 4_294_967_296)) | 0
    }
    for (let i = 0; i < 160; i += 2) {
      const eh = v[8] ?? 0,
        el = v[9] ?? 0,
        ah = v[0] ?? 0,
        al = v[1] ?? 0,
        bh = v[2] ?? 0,
        bl = v[3] ?? 0,
        ch = v[4] ?? 0,
        cl = v[5] ?? 0
      const s1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23)),
        s1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23))
      const choiceH = (eh & (v[10] ?? 0)) ^ (~eh & (v[12] ?? 0)),
        choiceL = (el & (v[11] ?? 0)) ^ (~el & (v[13] ?? 0))
      const oneL =
          ((v[15] ?? 0) >>> 0) + (s1l >>> 0) + (choiceL >>> 0) + ((k[i + 1] ?? 0) >>> 0) + ((w[i + 1] ?? 0) >>> 0),
        oneH = ((v[14] ?? 0) + s1h + choiceH + (k[i] ?? 0) + (w[i] ?? 0) + Math.floor(oneL / 4_294_967_296)) | 0
      const s0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25)),
        s0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25))
      const twoL = (s0l >>> 0) + (((al & bl) ^ (al & cl) ^ (bl & cl)) >>> 0),
        twoH = (s0h + ((ah & bh) ^ (ah & ch) ^ (bh & ch)) + Math.floor(twoL / 4_294_967_296)) | 0
      v.copyWithin(2, 0, 14)
      const down = ((v[9] ?? 0) >>> 0) + (oneL >>> 0),
        up = (oneL >>> 0) + (twoL >>> 0)
      v[8] = ((v[8] ?? 0) + oneH + Math.floor(down / 4_294_967_296)) | 0
      v[9] = down | 0
      v[0] = (oneH + twoH + Math.floor(up / 4_294_967_296)) | 0
      v[1] = up | 0
    }
    for (let i = 0; i < 16; i += 2) {
      const low = ((state[i + 1] ?? 0) >>> 0) + ((v[i + 1] ?? 0) >>> 0)
      state[i] = ((state[i] ?? 0) + (v[i] ?? 0) + Math.floor(low / 4_294_967_296)) | 0
      state[i + 1] = low | 0
    }
  }
}
function hashOf(password: string, salt: Uint8Array, spins: number): string {
  const sha = new Sha512(),
    first = new Uint8Array(salt.length + password.length * 2),
    view = new DataView(first.buffer)
  first.set(salt)
  for (let i = 0; i < password.length; i++) view.setUint16(salt.length + i * 2, password.charCodeAt(i), true)
  let hash = sha.digest(first)
  const next = new Uint8Array(68),
    count = new DataView(next.buffer)
  for (let i = 0; i < spins; i++) {
    next.set(hash)
    count.setUint32(64, i, true)
    hash = sha.digest(next)
  }
  return toBase64(hash)
}
export function lockedWith(password: string, seed: string): KeptXml {
  const salt = new Sha512().digest(Uint8Array.from(seed, (letter) => letter.charCodeAt(0) & 255)).slice(0, 16)
  return Schema.decodeUnknownSync(KeptXml)(
    writeXml(
      element('sheetProtection', {
        algorithmName: 'SHA-512',
        hashValue: hashOf(password, salt, turns),
        saltValue: toBase64(salt),
        spinCount: turns,
      }),
      false,
    ),
  )
}
function oldHash(password: string): string {
  let hash = 0
  for (let i = password.length - 1; i >= 0; i--)
    hash = (((hash >> 14) & 1) | ((hash << 1) & 0x7fff)) ^ password.charCodeAt(i)
  hash = (((hash >> 14) & 1) | ((hash << 1) & 0x7fff)) ^ password.length ^ 0xce4b
  return hash.toString(16).toUpperCase().padStart(4, '0')
}
export function opens(kept: KeptXml | undefined, password: string | undefined): 'yes' | 'no' | 'unknown' {
  if (kept === undefined) return 'yes'
  const e = readXml(kept),
    old = attribute(e, 'password'),
    hash = attribute(e, 'hashValue'),
    way = attribute(e, 'algorithmName')
  if (hash !== undefined)
    return password === undefined
      ? 'no'
      : way !== 'SHA-512'
        ? 'unknown'
        : hashOf(password, fromBase64(attribute(e, 'saltValue') ?? ''), Number(attribute(e, 'spinCount') ?? 0)) === hash
          ? 'yes'
          : 'no'
  return old === undefined || old === '0' || old === '0000'
    ? 'yes'
    : password !== undefined && oldHash(password) === old.toUpperCase().padStart(4, '0')
      ? 'yes'
      : 'no'
}
