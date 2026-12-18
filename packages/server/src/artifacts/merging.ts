import { isRefusal, standing, type Change, type Place, type StoredEdit, type Touch } from '@office/core'
import { z } from 'zod'
import { change as changeRows } from '../store/change.ts'
import type { ReviewItem } from '../store/review-item.ts'
import { printOfContent } from '../store/together/transaction.ts'
import type { HeldFile } from './held.ts'
import type { Opened, Work } from './keeper.ts'
import type { Moved, ReliedOn } from './marks.ts'
import { zonedNow } from './save.ts'
import { partsOfFile } from './marks.ts'

export interface Item { readonly place: string; readonly shownAt: string; readonly why: string; readonly main: unknown; readonly proposed: unknown; readonly based: string; readonly choice: string | undefined }
interface Meeting { readonly index: number; readonly places: readonly Place[]; readonly why: string }
const Relied = z.array(z.tuple([z.string(), z.array(z.tuple([z.string(), z.object({ mark: z.string(), revision: z.number() })]))]))
const editsOf = (branch: HeldFile): readonly StoredEdit[] => standing(branch.after(0)).flatMap((c) => c.recorded.edits)
const placesOf = (touches: readonly Touch[]): readonly Place[] => touches.flatMap((t) => ('writes' in t ? [t.writes] : 'joins' in t ? [t.joins] : 'uses' in t ? [t.uses] : []))
const shownIn = (held: HeldFile, place: Place): unknown => { const mark = held.file.markOf(place); return mark === undefined ? null : { mark, at: held.file.shownAt(place) ?? null } }

function meetings(main: HeldFile, edits: readonly StoredEdit[], now: string, theirs: readonly Change[]): { readonly met: readonly Meeting[]; readonly stopped: Meeting | undefined } {
  const met: Meeting[] = []
  const tried = main.file.accept(edits, { now, fresh: 'no' }, {
    allow: (touches, _edit, index) => {
      const other = theirs.find((c) => main.file.clashes(touches, c.recorded.touched))
      if (other !== undefined) met.push({ index, places: placesOf(touches), why: `${other.byName} changed this too, in version ${other.revision}` })
      return undefined
    },
  }, 'undo')
  if ('refusal' in tried) return { met, stopped: { index: tried.index, places: [], why: tried.refusal.message } }
  main.file.takeBack(tried)
  return { met, stopped: undefined }
}
function movedBy(main: HeldFile, changes: readonly Change[]): ReadonlyMap<string, string> {
  const out = new Map<string, string>()
  for (const c of changes) { const written = new Set(placesOf(c.recorded.touched).map(String)); for (const p of main.file.changed(c.recorded, new Set())) if (p.now !== undefined && !written.has(p.place)) out.set(p.place, p.shownAt) }
  return out
}
const dropped = (edits: readonly StoredEdit[], out: ReadonlySet<number>): readonly StoredEdit[] => edits.filter((_, i) => !out.has(i))

export async function tryMerge(work: Work, main: Opened, branch: Opened, choices: ReadonlyMap<string, ReviewItem>, stale: (relied: ReliedOn) => Promise<readonly Moved[]>): Promise<{ readonly items: readonly Item[]; readonly edits: readonly StoredEdit[] }> {
  const now = await zonedNow(work, main.row.workspace_id), { held } = main, edits = editsOf(branch.held), theirs = standing(held.after(branch.draft?.began_at ?? 0)).filter((c) => c.recorded.touched.length > 0)
  const items: Item[] = [], out = new Set<number>()
  const put = (place: string, shownAt: string, why: string, mine: unknown, proposed: unknown): string | undefined => {
    const based = printOfContent({ why, mine, proposed }), kept = choices.get(place), choice = kept?.based_on === based ? kept.choice ?? undefined : undefined
    if (!items.some((i) => i.place === place)) items.push({ place, shownAt, why, main: mine, proposed, based, choice })
    return choice
  }
  for (let turn = 0; turn <= edits.length; turn++) {
    const left = edits.map((e, i) => ({ e, i })).filter(({ i }) => !out.has(i)), { met, stopped } = meetings(held, dropped(edits, out), now, theirs)
    for (const m of met) for (const place of m.places.slice(0, 1)) {
      const choice = put(place, held.file.shownAt(place) ?? branch.held.file.shownAt(place) ?? 'A place that was deleted', m.why, shownIn(held, place), shownIn(branch.held, place)), at = left[m.index]?.i
      if (choice === 'main' && at !== undefined) out.add(at)
    }
    if (stopped === undefined) break
    const at = left[stopped.index]?.i ?? 0, name = `edit ${at}`
    put(name, 'A change that does not fit any more', stopped.why, null, edits[at]?.edit ?? null)
    out.add(at)
  }
  for (const moved of await stale(await reliedIn(work, branch))) if (partsOfFile(moved.file).branch === 'main') put(`relied ${moved.file} ${moved.place}`, moved.shownAt, 'The draft was made from this, and it has changed since', null, null)
  for (const item of results(held, branch.held, dropped(edits, out), now, theirs)) put(item.place, item.shownAt, item.why, item.main, item.proposed)
  return { items, edits: dropped(edits, out) }
}
function results(main: HeldFile, branch: HeldFile, edits: readonly StoredEdit[], now: string, theirs: readonly Change[]): readonly Omit<Item, 'based' | 'choice'>[] {
  if (theirs.length === 0 || edits.length === 0) return []
  const theirMoves = movedBy(main, theirs), before = new Map([...theirMoves].map(([place]) => [place, main.file.read({ what: 'content', place: theirMoves.get(place), after: undefined, limit: 1, role: 'editor' })]))
  const tried = main.file.accept(edits, { now, fresh: 'no' }, {}, 'undo')
  if ('refusal' in tried) return []
  const all = main.file.changed(tried, new Set()), written = new Set(placesOf(tried.touched).map(String))
  main.file.takeBack(tried)
  const had = new Set(branch.after(0).flatMap((c) => branch.file.changed(c.recorded, new Set()).filter((p) => p.error !== undefined).map((p) => p.place)))
  const both = all.filter((c) => c.now !== undefined && !written.has(c.place) && theirMoves.has(c.place)), wrong = all.filter((c) => c.error !== undefined && !had.has(c.place))
  const cellOf = (place: string): unknown => { const read = before.get(place); return read === undefined || isRefusal(read) ? null : read.cells?.[0]?.[0] ?? null }
  return [...both.slice(0, 20).map((c) => ({ place: c.place, shownAt: c.shownAt, why: 'Both sides changed what this comes to. This is what it would be after the merge', main: cellOf(c.place), proposed: c.now })),
    ...wrong.slice(0, 20).map((c) => ({ place: `error ${c.place}`, shownAt: c.shownAt, why: 'After the merge, this has an error', main: null, proposed: c.error }))]
}
async function reliedIn(work: Work, branch: Opened): Promise<ReliedOn> {
  const all = new Map<string, Map<string, { readonly mark: string; readonly revision: number }>>()
  for (const { relied } of await work.tx.all(changeRows.reliedIn, { branch: branch.held.key.branch, artifact: branch.row.id })) for (const [file, places] of Relied.parse(relied ?? [])) {
    const its = all.get(file) ?? new Map<string, { readonly mark: string; readonly revision: number }>()
    all.set(file, its)
    for (const [place, mark] of places) its.set(place, mark)
  }
  return all
}
