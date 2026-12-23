import type { ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'

export const close = (view: DeckView): void => {
  view.openDialog(undefined)
}
export const cancel = (view: DeckView): ReactNode => (
  <Press
    says="Cancel"
    look="plain"
    onPress={() => {
      close(view)
    }}
  />
)
