import type { Pdfium } from './engine.ts'
import { keepingEqual } from './stored-objects.ts'

type Save = (bytes: Uint8Array, change: (handle: number) => boolean) => Uint8Array | undefined

export function steadySave(pdfium: Pdfium, document: number): Save {
  const save: Save = (bytes, change) => pdfium.changed(bytes, change)
  if (!pdfium.calls.EPDF_IsEncrypted(document)) return save
  const readable = (bytes: Uint8Array) => save(bytes, (handle) => pdfium.calls.EPDF_RemoveEncryption(handle))
  return (bytes, change) => {
    const next = save(bytes, change)
    const before = next === undefined ? undefined : readable(bytes)
    const after = next === undefined ? undefined : readable(next)
    return next === undefined || before === undefined || after === undefined
      ? next
      : keepingEqual({ stored: bytes, readable: before }, { stored: next, readable: after })
  }
}
