import { isPreview, previewMeaning, previewOf } from '@office/core'
import { Over, Said } from '@office/draw/editor'
import type { ReactNode } from 'react'
import type { EntryKind } from '../connection/library.ts'
import { kindNames } from './kind-names.ts'

export const previewTag = (kind: EntryKind): string | undefined => (isPreview(kind) ? 'Preview' : undefined)
export const kindInWords = (kind: EntryKind): string =>
  isPreview(kind) ? `${kindNames[kind]}, preview` : kindNames[kind]
export function previewInWords(kind: EntryKind): string | undefined {
  const preview = previewOf(kind)
  return preview === undefined ? undefined : `${preview.says}. ${previewMeaning} ${preview.limits}`
}
export function PreviewTag({ kind, unheard }: { readonly kind: EntryKind; readonly unheard?: boolean }): ReactNode {
  const tag = previewTag(kind)
  return tag === undefined ? null : (
    <span className="ao-preview" aria-hidden={unheard}>
      <Said>{tag}</Said>
    </span>
  )
}
export function PreviewNotice({ kind }: { readonly kind: EntryKind }): ReactNode {
  const preview = previewOf(kind)
  return preview === undefined ? null : (
    <Over says="Preview: what this means" shown={<Said>Preview</Said>}>
      <div role="note" className="ao-preview-note">
        <b>{preview.says}</b>
        <p>{previewMeaning}</p>
        <p>{preview.limits}</p>
      </div>
    </Over>
  )
}
