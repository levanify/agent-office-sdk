import type { ReactNode } from 'react'
import type { DeckView } from './deck-view.ts'

export interface Open { readonly view: DeckView }
export function Jump({ view, at, title, says, shown }: Open & { readonly at: string; readonly title: string; readonly says: string; readonly shown?: string }): ReactNode {
  return <button type="button" className="ao-jump" onClick={() => { view.goToPlace(at) }}><b>{title}</b><span>{says}</span>{shown === undefined ? null : <em>{shown}</em>}</button>
}
