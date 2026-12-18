import { isRefusal, placeFrom, standing, type CellReply, type Change, type Place, type StoredEdit, type Touch } from '@office/core'
import { z } from 'zod'
import { change as changeRows } from '../store/change.ts'
import type { ReviewItem } from '../store/review-item.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import type { HeldFile } from './held.ts'
import type { Opened, Work } from './keeper.ts'
import type { Moved, ReliedOn } from './marks.ts'
import { zonedNow } from './save.ts'
import { partsOfFile } from './marks.ts'

export type Choice = 'main' | 'draft'
export interface Elsewhere { readonly file: string; readonly shownAt: string }
export interface Sides { readonly choices: readonly Choice[]; readonly before?: CellReply | undefined; readonly main?: CellReply | undefined; readonly draft?: CellReply | undefined; readonly merged?: CellReply | undefined; readonly elsewhere?: readonly Elsewhere[] | undefined; readonly changedBy?: string; readonly changedAt?: string }
export interface Item { readonly id: string; readonly place: string; readonly shownAt: string; readonly why: string; readonly sides: Sides; readonly based: string; readonly choice: string | undefined }
interface Found extends Omit<Item, 'id' | 'based' | 'choice'> { readonly at?: Place; readonly marks?: unknown }
interface Drafted { readonly edit: StoredEdit; readonly theirs: readonly Change[] }
interface Meeting { readonly index: number; readonly place: Place | undefined; readonly other: Change }
const Relied = z.array(z.tuple([z.string(), z.array(z.tuple([z.string(), z.object({ mark: z.string(), revision: z.number() })]))]))
const placesOf = (touches: readonly Touch[]): readonly Place[] => touches.flatMap((t) => ('writes' in t ? [t.writes] : 'joins' in t ? [t.joins] : 'uses' in t ? [t.uses] : []))
const changedBy = (change: Change | undefined) => (change === undefined ? {} : { changedBy: change.byName, changedAt: change.at })

function cellAt({ file }: HeldFile, place: Place | undefined): CellReply | undefined {
  const at = place === undefined ? undefined : file.shownAt(place), read = at === undefined ? undefined : file.read({ what: 'content', place: at, after: undefined, limit: 2, role: 'editor' })
  if (read === undefined || isRefusal(read)) return undefined
  const { cells = [], text = [] } = read, [row = []] = cells, [first] = text
  return cells.length === 1 && row.length === 1 ? row[0] : cells.length === 0 && text.length === 1 && first !== undefined ? { state: 'typed', value: first.text } : undefined
}
async function drafted(work: Work, main: Opened, branch: Opened): Promise<{ readonly edits: readonly Drafted[]; readonly theirs: readonly Change[] }> {
  const mine = standing(branch.held.after(0)), undone = new Set(mine.flatMap((c) => c.undoes)), began = branch.draft?.began_at ?? 0
  const at = new Map((await work.tx.all(changeRows.find, { ids: [...undone] })).map((c) => [c.id, c.revision])), sinceOf = (c: Change): number => c.undoes.reduce((least, id) => Math.min(least, at.get(id) ?? least), began)
  await work.reach(main.held, Math.min(began, ...mine.map(sinceOf)))
  const after = (since: number): readonly Change[] => standing(main.held.after(since)).filter((c) => c.recorded.touched.length > 0 && !undone.has(c.id))
  return { edits: mine.flatMap((c) => { const theirs = after(sinceOf(c)); return c.recorded.edits.map((edit) => ({ edit, theirs })) }), theirs: after(began) }
}
function meetings(main: HeldFile, edits: readonly Drafted[], now: string): { readonly met: readonly Meeting[]; readonly stopped: { readonly index: number; readonly why: string } | undefined } {
  const met: Meeting[] = []
  const tried = main.file.accept(edits.map((e) => e.edit), { now, fresh: 'no' }, {
    allow: (touches, _edit, index) => {
      const other = edits[index]?.theirs.findLast((c) => main.file.clashes(touches, c.recorded.touched)), [touch] = other === undefined ? [] : touches.filter((t) => main.file.clashes([t], other.recorded.touched))
      if (other !== undefined) met.push({ index, place: placesOf(touch === undefined ? touches : [touch])[0], other })
      return undefined
    },
  }, 'undo')
  if ('refusal' in tried) return { met, stopped: { index: tried.index, why: tried.refusal.message } }
  main.file.takeBack(tried)
  return { met, stopped: undefined }
}

export async function tryMerge(work: Work, main: Opened, branch: Opened, kept: ReadonlyMap<string, ReviewItem>, stale: (relied: ReliedOn) => Promise<readonly Moved[]>): Promise<{ readonly items: readonly Item[]; readonly edits: readonly StoredEdit[] }> {
  const now = await zonedNow(work, main.row.workspace_id), { held } = main, { edits, theirs } = await drafted(work, main, branch), items = new Map<string, { readonly found: Found; readonly id: string; readonly based: string; readonly choice: string | undefined }>(), out = new Set<number>(), movers = moversOf(held, theirs)
  const put = (found: Found): string | undefined => {
    const { why, marks = null, sides: { main: ours, draft: theirsNow, merged } } = found, based = printOfContent({ why, marks, main: ours, draft: theirsNow, merged }), had = kept.get(found.place), same = had?.based_on === based ? had : undefined, choice = same?.choice ?? undefined
    if (!items.has(found.place)) items.set(found.place, { found, id: same?.id ?? freshId('i'), based, choice })
    return choice
  }
  const left = (): readonly number[] => edits.map((_, i) => i).filter((i) => !out.has(i)), standingEdits = (): readonly Drafted[] => edits.filter((_, i) => !out.has(i))
  for (let turn = 0; turn <= edits.length; turn++) {
    const numbers = left(), { met, stopped } = meetings(held, standingEdits(), now)
    for (const { index, place, other } of met) {
      if (place === undefined) continue
      const at = numbers[index], choice = put({
        place, at: place, shownAt: held.file.shownAt(place) ?? branch.held.file.shownAt(place) ?? 'A place that was deleted', why: `${other.byName} changed this too, in version ${other.revision}`,
        sides: { choices: ['main', 'draft'], main: cellAt(held, place), draft: cellAt(branch.held, place), ...changedBy(other) }, marks: [held.file.markOf(place) ?? null, branch.held.file.markOf(place) ?? null],
      })
      if (choice === 'main' && at !== undefined) out.add(at)
    }
    if (stopped === undefined) break
    const at = numbers[stopped.index] ?? 0
    put({ place: `edit ${at}`, shownAt: 'A change that does not fit any more', why: stopped.why, sides: { choices: ['main'], ...changedBy(edits[at]?.theirs.at(-1)) }, marks: edits[at]?.edit.edit })
    out.add(at)
  }
  const reliedOn = (await stale(await reliedIn(work, branch))).filter((m) => partsOfFile(m.file).branch === 'main').map((moved): Found => {
    const place = placeFrom(moved.place), isHere = moved.file === main.row.id, source = isHere ? held : work.opened(moved.file)?.held, by = isHere ? movers.get(place) : undefined
    return { place: `relied ${moved.file} ${moved.place}`, ...(isHere ? { at: place } : {}), shownAt: isHere ? moved.shownAt : inAnotherFile, why: 'The draft was made from this, and it has changed since', sides: { choices: ['draft'], ...(isHere ? {} : { elsewhere: [{ file: partsOfFile(moved.file).artifact, shownAt: moved.shownAt }] }), ...(source === undefined ? {} : { main: cellAt(source, place) }), ...(isHere ? { draft: cellAt(branch.held, place) } : {}), ...changedBy(by) }, marks: source?.file.markOf(place) }
  })
  for (const found of withRest('relied', reliedOn)) put(found)
  for (const found of results(held, branch.held, standingEdits(), now, movers)) put(found)
  const all = [...items.values()], before = held.asOf(branch.draft?.began_at ?? 0, () => all.map(({ found }) => cellAt(held, found.at)))
  return { items: all.map(({ found: { place, shownAt, why, sides }, id, based, choice }, i) => ({ id, place, shownAt, why, based, choice, sides: { ...sides, before: before[i] } })), edits: standingEdits().map((e) => e.edit) }
}
const singly = 20, inAnotherFile = 'A place in another file'
function withRest(kind: string, all: readonly Found[]): readonly Found[] {
  const rest = all.slice(singly), [first] = rest
  if (first === undefined || rest.length === 1) return all
  const here = rest.filter((f) => f.sides.elsewhere === undefined), names = here.slice(0, 8).map((f) => f.shownAt).join(', ')
  return [...all.slice(0, singly), { place: `rest ${kind}`, shownAt: `${rest.length} more places${names === '' ? '' : `: ${names}${rest.length > 8 ? ' and others' : ''}`}`, why: first.why, sides: { choices: ['draft'], elsewhere: rest.flatMap((f) => f.sides.elsewhere ?? []) }, marks: rest.map(({ place, marks, sides }) => ({ place, marks, sides })) }]
}
function moversOf(main: HeldFile, changes: readonly Change[]): ReadonlyMap<string, Change> {
  const out = new Map<string, Change>()
  for (const c of changes) for (const place of [...placesOf(c.recorded.touched), ...main.file.changed(c.recorded, new Set()).map((p) => p.place)]) out.set(place, c)
  return out
}
function results(main: HeldFile, branch: HeldFile, edits: readonly Drafted[], now: string, movers: ReadonlyMap<string, Change>): readonly Found[] {
  if (movers.size === 0 || edits.length === 0) return []
  const tried = main.file.accept(edits.map((e) => e.edit), { now, fresh: 'no' }, {}, 'undo')
  if ('refusal' in tried) return []
  const all = main.file.changed(tried, new Set()), written = new Set(placesOf(tried.touched).map(String))
  main.file.takeBack(tried)
  const had = new Set(branch.after(0).flatMap((c) => branch.file.changed(c.recorded, new Set()).filter((p) => p.error !== undefined).map((p) => p.place)))
  const both = all.filter((c) => c.now !== undefined && !written.has(c.place) && movers.has(c.place)), wrong = all.filter((c) => c.error !== undefined && !had.has(c.place))
  const sidesOf = (place: Place, merged: CellReply | undefined): Sides => ({ choices: ['draft'], main: cellAt(main, place), draft: cellAt(branch, place), merged, ...changedBy(movers.get(place)) })
  return [...withRest('both', both.map((c) => ({ place: c.place, at: c.place, shownAt: c.shownAt, why: 'Both sides changed what this comes to', sides: sidesOf(c.place, c.now) }))),
    ...withRest('errors', wrong.map((c) => ({ place: `error ${c.place}`, at: c.place, shownAt: c.shownAt, why: 'After the merge, this has an error', sides: sidesOf(c.place, c.now), marks: c.error })))]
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
