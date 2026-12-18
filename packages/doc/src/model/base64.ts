const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'
const chunk = 12_288

export function base64(bytes: Uint8Array): string {
  const parts: string[] = []
  for (let start = 0; start < bytes.length; start += chunk) {
    const codes: number[] = [], end = Math.min(bytes.length, start + chunk)
    for (let i = start; i < end; i += 3) {
      const all = ((bytes[i] ?? 0) << 16) | ((bytes[i + 1] ?? 0) << 8) | (bytes[i + 2] ?? 0)
      codes.push(letters.charCodeAt(all >> 18), letters.charCodeAt((all >> 12) & 63), i + 1 < end ? letters.charCodeAt((all >> 6) & 63) : 61, i + 2 < end ? letters.charCodeAt(all & 63) : 61)
    }
    parts.push(String.fromCharCode(...codes))
  }
  return parts.join('')
}
export function fromBase64(text: string): Uint8Array {
  const value = new Uint8Array(128), length = text.replace(/(?<!=)=+$/, '').length, bytes = new Uint8Array(Math.floor((length * 3) / 4))
  for (let i = 0; i < letters.length; i++) value[letters.charCodeAt(i)] = i
  const at = (i: number): number => (i < length ? value[text.charCodeAt(i)] ?? 0 : 0)
  for (let i = 0, out = 0; i < length; i += 4) {
    const all = (at(i) << 18) | (at(i + 1) << 12) | (at(i + 2) << 6) | at(i + 3)
    for (const shift of [16, 8, 0]) if (out < bytes.length) bytes[out++] = (all >> shift) & 255
  }
  return bytes
}
