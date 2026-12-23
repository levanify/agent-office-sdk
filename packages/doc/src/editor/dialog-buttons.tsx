import type { ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import type { DocView } from './doc-view.ts'
export const close = (view: DocView): void => {
  view.openDialog(undefined)
}
export const cancel = (view: DocView): ReactNode => (
  <Press
    says="Cancel"
    look="plain"
    onPress={() => {
      close(view)
    }}
  />
)
