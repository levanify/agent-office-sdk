import { type Context, type SettleContext, type StoredEdit } from '@office/core'
import type { HeldFile } from './held.ts'
import type { Found } from './merged-parts.ts'
import type { PlacedLink } from './served-type.ts'

export interface Sides { readonly main: HeldFile; readonly branch: HeldFile }
export interface Newest { readonly edits: readonly StoredEdit[]; readonly shown: ReadonlyMap<string, string> }
const shownIn = ({ file }: HeldFile, ids: ReadonlySet<string>): ReadonlyMap<string, string> => new Map(file.links().filter((l) => ids.has(l.id)).map((l) => [l.id, l.shown]))

export function linksInside({ main, branch }: Sides, files: ReadonlySet<string>): readonly PlacedLink[] {
  const had = new Set(main.file.links().map((l) => `${l.id} ${l.artifact} ${l.mark}`))
  return branch.file.links().filter((l) => files.has(l.artifact) && l.artifact !== main.key.artifact && !had.has(`${l.id} ${l.artifact} ${l.mark}`))
}
export function withNewest(main: HeldFile, edits: readonly StoredEdit[], inside: readonly PlacedLink[], context: Context, settle: SettleContext): Newest {
  const ids = new Set(inside.map((l) => l.id)), { file } = main, plain = { edits, shown: new Map<string, string>() }
  if (ids.size === 0 || edits.length === 0) return plain
  const tried = file.accept(edits, settle, {}, 'undo')
  if ('refusal' in tried) return plain
  try {
    const there = file.links().filter((l) => ids.has(l.id)).map((l) => l.id), newer = there.length === 0 ? undefined : file.request([{ edit: 'updateLinks', links: there }], context, settle)
    if (newer === undefined || 'refusal' in newer) return { edits, shown: shownIn(main, ids) }
    const shown = shownIn(main, ids)
    file.takeBack(newer)
    return { edits: [...edits, ...newer.edits], shown }
  } finally { file.takeBack(tried) }
}
export function otherNumbers({ main }: Sides, inside: readonly PlacedLink[], shown: ReadonlyMap<string, string>): readonly Found[] {
  const now = new Map(main.file.links().map((l) => [l.id, l.shown]))
  return inside.flatMap((l): readonly Found[] => {
    const merged = shown.get(l.id), ours = now.get(l.id)
    return merged === undefined || merged === l.shown ? [] : [{
      place: `number ${l.id}`, shownAt: l.shownAt, why: 'This number comes from another file of the draft, and after the merge it is another one than the draft shows', marks: l.mark,
      sides: { choices: ['draft'], comesFrom: [l.artifact], ...(ours === undefined ? {} : { main: { state: 'calculated', value: ours } }), draft: { state: 'calculated', value: l.shown }, merged: { state: 'calculated', value: merged } },
    }]
  })
}
