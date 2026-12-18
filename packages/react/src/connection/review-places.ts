import type { ReplyOf } from './calls.ts'

type Fetched = ReplyOf<'fetch'>
type Difference = NonNullable<Fetched['differences']>[number]
export type Clash = NonNullable<Fetched['clashes']>[number]
export type Side = 'main' | 'draft'
export interface Shown { readonly cell: Clash['main']; readonly text: string | undefined }
export interface ReviewPlace {
  readonly place: string
  readonly why: readonly string[]
  readonly both: boolean
  readonly before: Shown | undefined
  readonly main: Shown | undefined
  readonly draft: Shown | undefined
  readonly merged: Shown | undefined
  readonly changedBy: string | undefined
  readonly changedAt: string | undefined
  readonly suggests: Side | undefined
  readonly choice: Side | undefined
  readonly decided: boolean
  readonly items: readonly { readonly item: string; readonly both: boolean }[]
}

const isSide = (word: string | undefined): Side | undefined => word === 'main' || word === 'draft' ? word : undefined
const shown = (cell: Clash['main'], text?: string): Shown | undefined => cell === undefined && text === undefined ? undefined : { cell, text }
const whyOf = ({ why, draft }: Clash): string => draft === undefined ? why.replace(' This is what it would be after the merge', ' The new result is neither of these, and shows once the draft is in') : why
const offersFile = ({ choices, why }: Clash): boolean => choices === undefined ? /changed this too/.test(why) : choices.includes('main')
export const clashPlaces = (clashes: readonly Clash[]): readonly string[] => [...new Set(clashes.filter((clash) => clash.main === undefined && clash.draft === undefined).map((clash) => clash.place))]

export function reviewed(clashes: readonly Clash[], differences: readonly Difference[], now: ReadonlyMap<string, Shown>): readonly ReviewPlace[] {
  const changes = new Map(differences.map((d) => [d.place, d]))
  return [...new Set(clashes.map((clash) => clash.place))].flatMap((place) => {
    const here = clashes.filter((clash) => clash.place === place), [first] = here, change = changes.get(place)
    if (first === undefined) return []
    const items = here.map((clash) => ({ item: clash.item, both: offersFile(clash) }))
    const leading = here.find(offersFile), both = leading !== undefined, from = leading ?? first
    return [{
      place, both, items, why: [...new Set((both ? [from] : here).map(whyOf))],
      before: shown(from.before) ?? (change === undefined ? undefined : shown(change.before, change.textBefore)),
      main: shown(from.main) ?? (change === undefined ? undefined : now.get(place)),
      draft: (both ? shown(from.draft) : undefined) ?? (change === undefined ? undefined : shown(change.after, change.textAfter)),
      merged: both ? undefined : shown(from.draft),
      changedBy: from.changedBy, changedAt: from.changedAt, suggests: isSide(from.suggests), choice: isSide(from.choice), decided: here.every((clash) => clash.choice !== undefined),
    }]
  })
}
