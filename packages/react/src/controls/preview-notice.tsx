import { previewMeaning, previewOf } from '@office/core'
import { Over, Said } from '@office/draw/editor'
import type { ReactNode } from 'react'
import type { EntryKind } from '../connection/library.ts'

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
