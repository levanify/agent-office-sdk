import type { CellReply } from './fields.ts'
import type { Place } from './place.ts'

export interface ChangedPlace { readonly place: Place; readonly shownAt: string; readonly link?: string; readonly was?: string; readonly now?: CellReply; readonly text?: string; readonly wrote?: true }
export interface ChangesAsked { readonly read: ReadonlySet<string>; readonly most: number; readonly each?: true }
export interface WhatChanged {
  readonly places: readonly ChangedPlace[]
  readonly errors: readonly { readonly place: string; readonly error: string }[]
  readonly notes: readonly string[]
  readonly moved?: number
  readonly notWritten: ReadonlySet<string>
}
const named = 8
export const namesInShort = (all: readonly string[]): string => `${all.slice(0, named).join(', ')}${all.length > named ? ` and ${all.length - named} more` : ''}`
