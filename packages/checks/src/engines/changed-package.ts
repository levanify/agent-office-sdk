import { bytesOfText, packFiles, textOfBytes, unpackFiles } from '@office/ooxml'

export function partOf(bytes: Uint8Array, path: string): string {
  const part = unpackFiles(bytes).get(path)
  if (part === undefined) throw new Error('Missing ' + path)
  return textOfBytes(part)
}
export function changedPackage(
  bytes: Uint8Array,
  changes: Readonly<Record<string, (text: string) => string>>,
): Uint8Array {
  return packFiles(
    [...unpackFiles(bytes)].map(([path, part]) => {
      const change = changes[path],
        text = textOfBytes(part),
        next = change?.(text)
      if (next === text) throw new Error('Nothing changed in ' + path)
      return { path, squeeze: path !== 'mimetype', bytes: next === undefined ? part : bytesOfText(next) }
    }),
  )
}
