import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'

export const bytesOfText = (text: string): Uint8Array => strToU8(text)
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
