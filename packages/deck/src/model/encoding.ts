const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'
const codes: readonly number[] = [0, 1, 2, 3] as const

export function base64(bytes: Uint8Array): string {
  const parts: string[] = []
  for (let start = 0; start < bytes.length; start += 12_288) {
    const chunk: number[] = [], end = Math.min(bytes.length, start + 12_288)
    for (let i = start; i < end; i += 3) {
      const a = bytes[i] ?? 0, b = bytes[i + 1] ?? 0, c = bytes[i + 2] ?? 0, all = (a << 16) | (b << 8) | c, left = end - i
      for (const n of codes) chunk.push(n > left ? 61 : letters.charCodeAt((all >> (18 - 6 * n)) & 63))
    }
    parts.push(String.fromCharCode(...chunk))
  }
  return parts.join('')
}
export function fromBase64(text: string): Uint8Array {
  const value = new Uint8Array(128)
  for (let i = 0; i < letters.length; i++) value[letters.charCodeAt(i)] = i
  let length = text.length
  while (length > 0 && text.charCodeAt(length - 1) === 61) length--
  const bytes = new Uint8Array(Math.floor((length * 3) / 4))
  let at = 0
  for (let i = 0; i < length; i += 4) {
    const all = ((value[text.charCodeAt(i)] ?? 0) << 18) | ((value[text.charCodeAt(i + 1)] ?? 0) << 12) | ((i + 2 < length ? value[text.charCodeAt(i + 2)] ?? 0 : 0) << 6) | (i + 3 < length ? value[text.charCodeAt(i + 3)] ?? 0 : 0)
    if (at < bytes.length) bytes[at++] = all >> 16
    if (at < bytes.length) bytes[at++] = (all >> 8) & 255
    if (at < bytes.length) bytes[at++] = all & 255
  }
  return bytes
}

const mask = 0xffffffff
export function contentMark(bytes: Uint8Array): string {
  let a = 0xdeadbeef, b = 0x41c6ce57, c = 0x9e3779b9, d = 0x85ebca6b
  for (let i = 0; i < bytes.length; i++) {
    const x = bytes[i] ?? 0
    a = Math.imul(a ^ x, 2_654_435_761)
    b = Math.imul(b ^ x, 1_597_334_677)
    c = Math.imul(c ^ (x + i), 2_246_822_507)
    d = Math.imul(d ^ (x + (i << 1)), 3_266_489_909)
  }
  return [a, b, c, d].map((n, i, all) => (((n ^ ((all[(i + 1) % 4] ?? 0) >>> 15)) & mask) >>> 0).toString(16).padStart(8, '0')).join('')
}
