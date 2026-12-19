import type { ActionName } from '@office/core'

export type Fields = Readonly<Record<string, unknown>>
export type Kind = 'spreadsheet' | 'deck' | 'document' | 'folder'
export type Who = 'boss' | 'mia' | 'omar'
export type Step =
  | { readonly makes: string; readonly type: Kind; readonly title: string; readonly in?: string; readonly edits?: readonly Fields[]; readonly by?: Who }
  | { readonly edits: readonly Fields[]; readonly of: string; readonly draft?: string; readonly as?: string; readonly by?: Who }
  | { readonly act: ActionName; readonly with: Fields; readonly as?: string; readonly by?: Who }
  | { readonly sends: string; readonly name: string; readonly what: 'filing' | 'picture' | { readonly downloaded: string; readonly changed: readonly [string, string] }; readonly by?: Who }
  | { readonly refused: string; readonly step: Step }
export type Truth =
  | { readonly of: string; readonly at?: string; readonly says?: readonly string[]; readonly neverSays?: readonly string[]; readonly inDraft?: boolean }
  | { readonly of: string; readonly after: readonly Fields[] }
  | { readonly inside: string; readonly has?: readonly string[]; readonly hasNot?: readonly string[] }
  | { readonly gone: string }
  | { readonly person: Who; readonly may: 'read' | 'edit' | 'nothing'; readonly of: string }
  | { readonly remarks: string; readonly open: readonly string[]; readonly done?: readonly string[] }
  | { readonly links: string; readonly show: readonly string[] }
  | { readonly sourced: string; readonly at: readonly string[] }
  | { readonly saved: string; readonly part: string; readonly has?: readonly string[]; readonly hasNot?: readonly string[] }
  | { readonly drafts: string; readonly are: readonly ('private' | 'review' | 'merged' | 'closed')[] }
  | { readonly same: string }
  | { readonly handedOut: string; readonly as: 'office' | 'pdf' | 'png' | 'csv' }
export interface Task {
  readonly name: string
  readonly asked: string
  readonly given: readonly Step[]
  readonly does: readonly Step[]
  readonly finds?: Readonly<Record<string, readonly [Kind, string]>>
  readonly personSays?: 'no'
  readonly holds: readonly Truth[]
}
export type Known = Readonly<Record<string, unknown>>
function found(name: string, known: Known): unknown {
  let at: unknown = known
  for (const part of name.split('.')) {
    if (typeof at !== 'object' || at === null || !(part in at)) throw new Error(`The task names {${name}}, and nothing is known by that name`)
    at = Object.entries(at).find(([key]) => key === part)?.[1]
  }
  return at
}
export function filled(value: unknown, known: Known): unknown {
  if (typeof value === 'string') { const name = /^\{([a-zA-Z][\w.]*)\}$/.exec(value)?.[1]; return name === undefined ? value : found(name, known) }
  if (Array.isArray(value)) return value.map((each: unknown) => filled(each, known))
  return typeof value === 'object' && value !== null ? Object.fromEntries(Object.entries(value).map(([key, each]) => [key, filled(each, known)])) : value
}
