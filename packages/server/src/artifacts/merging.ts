import { isRefusal, placeFrom, standing, type CellReply, type Change, type ChangesAsked, type Place, type StoredEdit, type Touch } from '@office/core'
import { z } from 'zod'
import { change as changeRows } from '../store/change.ts'
import type { ReviewItem } from '../store/review-item.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import type { HeldFile } from './held.ts'
import type { Opened, Work } from './keeper.ts'
import type { Moved, ReliedOn } from './marks.ts'
import { zonedNow } from './save.ts'
import { partsOfFile } from './marks.ts'
import { inSmallerPieces, meetings, placeIn, placesWritten, type Hit, type Kind, type Meeting, type Piece, type Stopped } from './pieces.ts'

export type Choice = 'main' | 'draft'
export interface Elsewhere { readonly file: string; readonly shownAt: string }
export interface Sides { readonly choices: readonly Choice[]; readonly before?: CellReply | undefined; readonly main?: CellReply | undefined; readonly draft?: CellReply | undefined; readonly merged?: CellReply | undefined; readonly elsewhere?: readonly Elsewhere[] | undefined; readonly changedBy?: string; readonly changedAt?: string }
export interface Item { readonly id: string; readonly place: string; readonly shownAt: string; readonly why: string; readonly sides: Sides; readonly based: string; readonly choice: string | undefined }
interface Found extends Omit<Item, 'id' | 'based' | 'choice'> { readonly at?: Place; readonly marks?: unknown }
const Relied = z.array(z.tuple([z.string(), z.array(z.tuple([z.string(), z.object({ mark: z.string(), revision: z.number() })]))]))
const placesOf = (touches: readonly Touch[]): readonly Place[] => touches.flatMap((t) => placeIn(t) ?? [])
const changedBy = (change: Change | undefined) => (change === undefined ? {} : { changedBy: change.byName, changedAt: change.at })

function cellAt({ file }: HeldFile, place: Place | undefined): CellReply | undefined {
  const at = place === undefined ? undefined : file.shownAt(place), read = at === undefined ? undefined : file.read({ what: 'content', place: at, after: undefined, limit: 2, role: 'editor' })
  if (read === undefined || isRefusal(read)) return undefined
  const { cells = [], text = [] } = read, [row = []] = cells, [first] = text
  return cells.length === 1 && row.length === 1 ? row[0] : cells.length === 0 && text.length === 1 && first !== undefined ? { state: 'typed', value: first.text } : undefined
}
async function drafted(work: Work, main: Opened, branch: Opened): Promise<{ readonly edits: readonly Piece[]; readonly theirs: readonly Change[] }> {
  const mine = standing(branch.held.after(0)), undone = new Set(mine.flatMap((c) => c.undoes)), began = branch.draft?.began_at ?? 0
  const at = new Map((await work.tx.all(changeRows.find, { ids: [...undone] })).map((c) => [c.id, c.revision])), sinceOf = (c: Change): number => c.undoes.reduce((least, id) => Math.min(least, at.get(id) ?? least), began)
  await work.reach(main.held, Math.min(began, ...mine.map(sinceOf)))
  const after = (since: number): readonly Change[] => standing(main.held.after(since)).filter((c) => c.recorded.touched.length > 0 && !undone.has(c.id))
  return { edits: mine.flatMap((c) => { const theirs = after(sinceOf(c)); return c.recorded.edits.map((edit) => ({ edit, theirs })) }), theirs: after(began) }
}
const whyOf = ({ kind, other, ask }: Hit): string => {
  if (ask !== undefined) return ask.why
  const when = other === undefined ? '' : `, in version ${other.revision}`, name = other?.byName ?? 'Somebody'
  switch (kind) {
    case 'total': return `${name} added a number to this total too, or took one away${when}. Both together may count something twice`
    case 'meaning': return `${name} changed what numbers here mean, such as their unit, their currency or their scale${when}`
    case 'look': return `${name} changed how this looks too${when}`
    case 'rests': return `${name} changed what this rests on${when}`
    case 'asked': case 'content': return `${name} changed this too${when}`
  }
}
interface Clashing { readonly main: HeldFile; readonly branch: HeldFile }
const namesOf = ({ main, branch }: Clashing, places: readonly Place[]): string => {
  const shown = [...new Set(places.map((p) => main.file.shownAt(p) ?? branch.file.shownAt(p) ?? 'a place that was deleted'))]
  return `${shown.slice(0, 8).join(', ')}${shown.length > 8 ? ` and ${shown.length - 8} more places` : ''}`
}
const rank: Readonly<Record<Kind, number>> = { asked: 0, content: 1, total: 2, meaning: 3, rests: 4, look: 5 }
function clashOf(sides: Clashing, { hits }: Meeting): Found | undefined {
  const worst = Math.min(...hits.map((h) => rank[h.kind])), its = hits.filter((h) => rank[h.kind] === worst), [first] = its
  if (first === undefined) return undefined
  const { main, branch } = sides, { place, kind, other } = first
  return {
    place: its.length === 1 ? place : `${place} and ${printOfContent(its.map((h) => h.place))}`, at: place, shownAt: namesOf(sides, its.map((h) => h.place)), why: whyOf(first),
    sides: { choices: ['main', 'draft'], main: cellAt(main, place), draft: cellAt(branch, place), ...changedBy(other) }, marks: [kind, ...its.map((h) => [main.file.markOf(h.place) ?? null, branch.file.markOf(h.place) ?? null])],
  }
}
const isSameOnBoth = ({ main, branch }: Clashing, { hits, writesOnly }: Meeting): boolean => {
  const mark = writesOnly === undefined || hits.some((h) => h.kind !== 'content' && h.kind !== 'look') ? undefined : main.file.markOf(writesOnly)
  return writesOnly !== undefined && mark !== undefined && mark === branch.file.markOf(writesOnly)
}
function lostOf(sides: Clashing, { edit, theirs }: Piece, { refusal }: Stopped, now: string): Found | undefined {
  if (refusal.refused === 'deleted' && edit.edit.startsWith('delete')) return undefined
  const places = placesWritten(sides.branch, edit, now), [place] = places
  return {
    place: `lost ${printOfContent(edit.recorded)}`, ...(place === undefined ? {} : { at: place }), shownAt: places.length === 0 ? 'A change that does not fit any more' : namesOf(sides, places), why: `What the draft did here does not fit any more. ${refusal.message}`,
    sides: { choices: ['main'], ...(place === undefined ? {} : { draft: cellAt(sides.branch, place) }), ...changedBy(theirs.at(-1)) }, marks: edit.edit,
  }
}

export async function tryMerge(work: Work, main: Opened, branch: Opened, kept: ReadonlyMap<string, ReviewItem>, stale: (relied: ReliedOn) => Promise<readonly Moved[]>): Promise<{ readonly items: readonly Item[]; readonly edits: readonly StoredEdit[] }> {
  const now = await zonedNow(work, main.row.workspace_id), { held } = main, { edits, theirs } = await drafted(work, main, branch), items = new Map<string, { readonly found: Found; readonly id: string; readonly based: string; readonly choice: string | undefined }>(), movers = moversOf(held, theirs)
  const sides: Clashing = { main: held, branch: branch.held }, asks = branch.draft?.asks ?? [], met = new Set<Place>()
  const put = (found: Found): string | undefined => {
    const { why, marks = null, sides: { main: ours, draft: theirsNow, merged } } = found, based = printOfContent({ why, marks, main: ours, draft: theirsNow, merged }), had = kept.get(found.place), same = had?.based_on === based ? had : undefined, choice = same?.choice ?? undefined
    if (!items.has(found.place)) items.set(found.place, { found, id: same?.id ?? freshId('i'), based, choice })
    return choice
  }
  let pieces: readonly Piece[] = edits
  for (;;) {
    const look = meetings(held, pieces, asks, now), smaller = inSmallerPieces(held, pieces, look), out = new Set<number>()
    if (smaller !== undefined) { pieces = smaller; continue }
    for (const meeting of look.met) {
      for (const { ask } of meeting.hits) if (ask !== undefined) met.add(ask.place)
      const found = isSameOnBoth(sides, meeting) ? undefined : clashOf(sides, meeting)
      if (found === undefined || put(found) === 'main') out.add(meeting.index)
    }
    const { stopped } = look, gone = stopped === undefined ? undefined : pieces[stopped.index]
    if (stopped !== undefined && gone !== undefined) { const lost = lostOf(sides, gone, stopped, now); if (lost !== undefined) put(lost); out.add(stopped.index) }
    if (out.size === 0) break
    pieces = pieces.filter((_, i) => !out.has(i))
  }
  for (const { place, shownAt, why } of asks) if (!met.has(place)) put({ place: `asked ${place}`, at: place, shownAt, why, sides: { choices: ['draft'], main: cellAt(held, place), draft: cellAt(branch.held, place) } })
  const reliedOn = (await stale(await reliedIn(work, branch))).filter((m) => partsOfFile(m.file).branch === 'main').map((moved): Found => {
    const place = placeFrom(moved.place), isHere = moved.file === main.row.id, source = isHere ? held : work.opened(moved.file)?.held, by = isHere ? movers.get(place) : undefined
    return { place: `relied ${moved.file} ${moved.place}`, ...(isHere ? { at: place } : {}), shownAt: isHere ? moved.shownAt : inAnotherFile, why: 'The draft was made from this, and it has changed since', sides: { choices: ['draft'], ...(isHere ? {} : { elsewhere: [{ file: partsOfFile(moved.file).artifact, shownAt: moved.shownAt }] }), ...(source === undefined ? {} : { main: cellAt(source, place) }), ...(isHere ? { draft: cellAt(branch.held, place) } : {}), ...changedBy(by) }, marks: source?.file.markOf(place) }
  })
  for (const found of withRest('relied', reliedOn)) put(found)
  for (const found of results(held, branch.held, pieces, now, movers)) put(found)
  const all = [...items.values()], before = held.asOf(branch.draft?.began_at ?? 0, () => all.map(({ found }) => cellAt(held, found.at)))
  return { items: all.map(({ found: { place, shownAt, why, sides }, id, based, choice }, i) => ({ id, place, shownAt, why, based, choice, sides: { ...sides, before: before[i] } })), edits: pieces.map((p) => p.edit) }
}
const singly = 20, inAnotherFile = 'A place in another file'
function withRest(kind: string, all: readonly Found[]): readonly Found[] {
  const rest = all.slice(singly), [first] = rest
  if (first === undefined || rest.length === 1) return all
  const here = rest.filter((f) => f.sides.elsewhere === undefined), names = here.slice(0, 8).map((f) => f.shownAt).join(', ')
  return [...all.slice(0, singly), { place: `rest ${kind}`, shownAt: `${rest.length} more places${names === '' ? '' : `: ${names}${rest.length > 8 ? ' and others' : ''}`}`, why: first.why, sides: { choices: ['draft'], elsewhere: rest.flatMap((f) => f.sides.elsewhere ?? []) }, marks: rest.map(({ place, marks, sides }) => ({ place, marks, sides })) }]
}
const everything = (): ChangesAsked => ({ read: new Set(), most: Number.POSITIVE_INFINITY })
function moversOf(main: HeldFile, changes: readonly Change[]): ReadonlyMap<string, Change> {
  const out = new Map<string, Change>()
  for (const c of changes) for (const place of [...placesOf(c.recorded.touched), ...main.file.changed(c.recorded, everything()).places.map((p) => p.place)]) out.set(place, c)
  return out
}
function results(main: HeldFile, branch: HeldFile, edits: readonly Piece[], now: string, movers: ReadonlyMap<string, Change>): readonly Found[] {
  if (movers.size === 0 || edits.length === 0) return []
  const tried = main.file.accept(edits.map((e) => e.edit), { now, fresh: 'no' }, {}, 'undo')
  if ('refusal' in tried) return []
  const { places, errors } = main.file.changed(tried, everything()), failing = errors.map(({ place, error }) => { const at = main.file.placeOf(place); return { shownAt: place, error, at, now: cellAt(main, at) } })
  main.file.takeBack(tried)
  const had = new Set(branch.after(0).flatMap((c) => branch.file.changed(c.recorded, everything()).errors.map((e) => branch.file.placeOf(e.place))))
  const both = places.filter((c) => c.now !== undefined && c.wrote === undefined && movers.has(c.place)), wrong = failing.filter((e) => !had.has(e.at) && cellAt(main, e.at)?.error !== e.error)
  const sidesOf = (place: Place | undefined, merged: CellReply | undefined): Sides => ({ choices: ['draft'], main: cellAt(main, place), draft: cellAt(branch, place), merged, ...changedBy(place === undefined ? undefined : movers.get(place)) })
  return [...withRest('both', both.map((c) => ({ place: c.place, at: c.place, shownAt: c.shownAt, why: 'Both sides changed what this comes to', sides: sidesOf(c.place, c.now) }))),
    ...withRest('errors', wrong.map(({ at, shownAt, error, now: merged }) => ({ place: `error ${at ?? shownAt}`, ...(at === undefined ? {} : { at }), shownAt, why: 'After the merge, this has an error', sides: sidesOf(at, merged), marks: error })))]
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
