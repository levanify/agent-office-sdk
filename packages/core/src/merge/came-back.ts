import type { StoredEdit } from '../changes/change.ts'
import type { Place } from '../define/place.ts'

export interface Asked { readonly place: Place; readonly shownAt: string; readonly why: string }
export interface CameBack {
  readonly edits: readonly StoredEdit[]
  readonly asks: readonly Asked[]
  readonly twins: readonly Place[]
  readonly notes: readonly string[]
}
export interface Returning {
  readonly mine: Uint8Array
  readonly gave: Uint8Array
  readonly came: Uint8Array
  readonly name: string
  readonly now: string
  readonly ids: { readonly next: () => string }
  readonly who?: { readonly person: string; readonly isOwner: boolean }
}
export const mayChangeWordsOf = (who: Returning['who'], author: string): boolean => who === undefined || who.isOwner || who.person === author
