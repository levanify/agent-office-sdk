import type { ReplyOf } from './calls.ts'

type Fetched = ReplyOf<'fetch'>
type Difference = NonNullable<Fetched['differences']>[number]
export type Clash = NonNullable<Fetched['clashes']>[number]
export type Side = 'main' | 'draft' | 'both'
export interface Shown { readonly cell: Clash['main']; readonly text: string | undefined }
export interface SidesNow { readonly main: Shown | undefined; readonly draft: Shown | undefined }
export interface Held { readonly item: string; readonly places: number }
export interface HeldPlace { readonly place: string; readonly before: Shown | undefined; readonly main: Shown | undefined; readonly draft: Shown | undefined; readonly merged: Shown | undefined }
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
  readonly suggestedBy: string | undefined
  readonly suggestsWhy: string | undefined
  readonly cannotTell: boolean
  readonly decidedBy: string | undefined
  readonly decidedByAgent: boolean
  readonly decidedWhy: string | undefined
  readonly stillOpen: readonly string[]
  readonly choice: Side | undefined
  readonly decided: boolean
  readonly held: Held | undefined
  readonly items: readonly { readonly item: string; readonly choices: readonly Side[] }[]
}

const isSide = (word: string | undefined): Side | undefined => word === 'main' || word === 'draft' || word === 'both' ? word : undefined
const shown = (cell: Clash['main'], text?: string): Shown | undefined => cell === undefined && text === undefined ? undefined : { cell, text }
const choicesOf = ({ choices = ['main', 'draft'] }: Clash): readonly Side[] => choices.flatMap((choice) => isSide(choice) ?? [])
const offersBoth = (clash: Clash): boolean => choicesOf(clash).length > 1
export const choiceFor = (choices: readonly Side[], side: Side): Side => [side, ...(side === 'both' ? ['draft' as const] : [])].find((one) => choices.includes(one)) ?? choices[0] ?? side
export const clashPlaces = (clashes: readonly Clash[]): readonly string[] => [...new Set(clashes.filter((clash) => clash.main === undefined && clash.draft === undefined && clash.holds === undefined).map((clash) => clash.place))]

export const heldPlace = ({ place, before, main, draft, merged }: Clash): HeldPlace => ({ place, before: shown(before), main: shown(main), draft: shown(draft), merged: shown(merged) })

const rankOf = ({ both, held }: ReviewPlace): number => both ? 0 : held === undefined ? 1 : 2
export function reviewed(clashes: readonly Clash[], differences: readonly Difference[], now: ReadonlyMap<string, SidesNow>): readonly ReviewPlace[] {
  const changes = new Map(differences.map((d) => [d.place, d]))
  return [...new Set(clashes.map((clash) => clash.place))].flatMap((place) => {
    const here = clashes.filter((clash) => clash.place === place), [first] = here, change = changes.get(place)
    if (first === undefined) return []
    const items = here.map((clash) => ({ item: clash.item, choices: choicesOf(clash) }))
    const leading = here.find(offersBoth), both = leading !== undefined, from = leading ?? first, unsure = here.find((clash) => clash.suggests === 'cannot_tell' && clash.choice === undefined)
    return [{
      place, both, items, held: first.holds === undefined ? undefined : { item: first.item, places: first.holds }, why: [...new Set((both ? [from] : here).map(({ why }) => why))],
      before: shown(from.before) ?? (change === undefined ? undefined : shown(change.before, change.textBefore)),
      main: shown(from.main) ?? now.get(place)?.main,
      draft: shown(from.draft) ?? (change === undefined ? now.get(place)?.draft : shown(change.after, change.textAfter)),
      merged: shown(here.find((clash) => clash.merged !== undefined)?.merged),
      changedBy: from.changedBy, changedAt: from.changedAt, 
      suggests: isSide(from.suggests), suggestedBy: (unsure ?? from).suggestedBy, suggestsWhy: (unsure ?? from).suggestsWhy, cannotTell: unsure !== undefined, decidedBy: from.decidedBy, decidedByAgent: from.decidedVia === 'agent', decidedWhy: from.decidedWhy, stillOpen: [...new Set(here.filter((clash) => clash.choice === undefined).map(({ why }) => why))], choice: isSide(from.choice), decided: here.every((clash) => clash.choice !== undefined),
    }]
  }).sort((one, other) => rankOf(one) - rankOf(other))
}
