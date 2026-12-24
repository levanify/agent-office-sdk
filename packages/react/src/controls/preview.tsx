import { isPreview } from '@office/core'
import { Said } from '@office/draw/editor'
import type { ReactNode } from 'react'
import type { EntryKind } from '../connection/library.ts'
import { kindNames } from './kind-names.ts'

export const previewTag = (kind: EntryKind): string | undefined => (isPreview(kind) ? 'Preview' : undefined)
export const kindInWords = (kind: EntryKind): string =>
  isPreview(kind) ? `${kindNames[kind]}, preview` : kindNames[kind]
export function PreviewTag({ kind, unheard }: { readonly kind: EntryKind; readonly unheard?: boolean }): ReactNode {
  const tag = previewTag(kind)
  return tag === undefined ? null : (
    <span className="ao-preview" aria-hidden={unheard}>
      <Said>{tag}</Said>
    </span>
  )
}
