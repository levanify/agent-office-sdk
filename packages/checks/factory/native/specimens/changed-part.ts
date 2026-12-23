import { packFiles, unpackFiles } from '@office/ooxml'

export function changed(bytes: Uint8Array, part: string, change: (text: string) => string): Uint8Array {
  const files = new Map(unpackFiles(bytes)),
    before = new TextDecoder().decode(files.get(part)),
    after = change(before)
  if (after === before) throw new Error('Nothing changed in ' + part)
  files.set(part, new TextEncoder().encode(after))
  return packFiles([...files].map(([path, its]) => ({ path, bytes: its, squeeze: true })))
}
