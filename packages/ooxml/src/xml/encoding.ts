import { gunzipSync, strFromU8, strToU8, unzipSync, unzlibSync, zipSync, zlibSync } from 'fflate'

export const bytesOfText = (text: string): Uint8Array => strToU8(text)
export function strictUtf8(bytes: Uint8Array): string | undefined {
  const text = strFromU8(bytes)
  if (!text.includes('�')) return text
  const encoded = bytesOfText(text)
  return bytes.length === encoded.length && bytes.every((byte, index) => byte === encoded[index]) ? text : undefined
}
export function textOfBytes(bytes: Uint8Array): string {
  const little = bytes[0] === 0xff && bytes[1] === 0xfe
  if (!little && !(bytes[0] === 0xfe && bytes[1] === 0xff)) return strFromU8(bytes)
  const parts: string[] = []
  for (let i = 2; i + 1 < bytes.length; i += 2) parts.push(String.fromCharCode(((bytes[little ? i : i + 1]) ?? 0) | ((bytes[little ? i + 1 : i] ?? 0) << 8)))
  return parts.join('')
}

export interface PackedFile { readonly path: string; readonly bytes: Uint8Array; readonly squeeze: boolean }
export function packFiles(files: readonly PackedFile[]): Uint8Array {
  const packed: Record<string, [Uint8Array, { readonly level: 0 | 1 }]> = {}
  for (const f of files) packed[f.path] = [f.bytes, { level: f.squeeze ? 1 : 0 }]
  return zipSync(packed, { mtime: '1980-01-01T00:00:00' })
}
export const unpackFiles = (bytes: Uint8Array): ReadonlyMap<string, Uint8Array> => new Map(Object.entries(unzipSync(bytes)))
const mostTimes = 1_040
export function inflated(bytes: Uint8Array, size: number): Uint8Array | undefined {
  if (size > bytes.length * mostTimes + 1_000) return undefined
  const packed = bytes[0] === 0x1f && bytes[1] === 0x8b
  try { return packed ? gunzipSync(bytes, { out: new Uint8Array(size) }) : unzlibSync(bytes, { out: new Uint8Array(size) }) } catch (error) { if (error instanceof Error && 'code' in error) return undefined; throw error }
}
export const deflated = (bytes: Uint8Array): Uint8Array => zlibSync(bytes, { level: 6 })
export const sizeWhenInflated = (bytes: Uint8Array): number => bytes.subarray(-4).reduceRight((sum, b) => sum * 256 + b, 0)
