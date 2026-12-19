import { isRefusal, namesInShort, type CellReply, type Change, type ChangedPlace, type ChangesAsked, type Context, type Place, type Recorded, type StoredEdit, type Touch } from '@office/core'
import type { Ask } from '../store/draft-file.ts'
import { printOfContent } from '../store/together/transaction.ts'
import type { HeldFile } from './held.ts'
import { fittedTo, inSmallerPieces, meetings, placeIn, placesWritten, written, type Hit, type Kind, type Meeting, type Piece, type Stopped } from './pieces.ts'
import { proposedWording, type ProposedWording } from './proposed-wording.ts'

export type Choice = 'main' | 'draft' | 'both'
export interface Elsewhere { readonly file: string; readonly shownAt: string }
export interface Sides { readonly choices: readonly Choice[]; readonly before?: CellReply | undefined; readonly main?: CellReply | undefined; readonly draft?: CellReply | undefined; readonly merged?: CellReply | undefined; readonly elsewhere?: readonly Elsewhere[] | undefined; readonly comesFrom?: readonly string[]; readonly changedBy?: string; readonly changedAt?: string }
export interface Result { readonly shownAt: string; readonly why: string; readonly sides: Sides }
export interface Item extends Result { readonly id: string; readonly place: string; readonly based: string; readonly choice: string | undefined; readonly rest: readonly Result[] }
export interface Found extends Result { readonly place: string; readonly at?: Place; readonly marks?: unknown; readonly rest?: readonly Found[] }
const placesOf = (touches: readonly Touch[]): readonly Place[] => touches.flatMap((t) => placeIn(t) ?? [])
export const changedBy = (change: Change | undefined) => (change === undefined ? {} : { changedBy: change.byName, changedAt: change.at })

export function cellAt({ file }: HeldFile, place: Place | undefined): CellReply | undefined {
  const at = place === undefined ? undefined : file.shownAt(place), read = at === undefined ? undefined : file.read({ what: 'content', place: at, after: undefined, limit: 2, role: 'editor' })
  if (read === undefined || isRefusal(read)) return undefined
  const { cells = [], text = [] } = read, [row = []] = cells, [first] = text
  return cells.length === 1 && row.length === 1 ? row[0] : cells.length === 0 && text.length === 1 && first !== undefined ? { state: 'typed', value: first.text } : undefined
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
export interface Clashing { readonly main: HeldFile; readonly branch: HeldFile; readonly context: Context }
const namesOf = ({ main, branch }: Clashing, places: readonly Place[]): string => {
  const shown = [...new Set(places.map((p) => main.file.shownAt(p) ?? branch.file.shownAt(p) ?? 'a place that was deleted'))]
  return `${shown.slice(0, 8).join(', ')}${shown.length > 8 ? ` and ${shown.length - 8} more places` : ''}`
}
const rank: Readonly<Record<Kind, number>> = { asked: 0, content: 1, total: 2, meaning: 3, rests: 4, look: 5 }
const wordingIn = ({ main, branch, context }: Clashing, { hits: [only, ...others], writes }: Meeting): ProposedWording | undefined => (only?.kind === 'content' && others.length === 0 && writes.length === 1 && writes[0] === only.place ? proposedWording(main, branch, only.place, context) : undefined)
const movers: ReadonlySet<string> = new Set(['moveCells', 'sort'])
function alsoIn(sides: Clashing, { writes, opens }: Meeting, shown: readonly Place[], edit: string | undefined): string {
  const beside = writes.filter((p) => !shown.includes(p)), goes = [...(beside.length === 0 ? [] : [`wrote ${namesOf(sides, beside)}`]), ...(opens.length === 0 ? [] : [`puts something new after ${opens.map((p) => (p === 'start' ? 'the start' : namesOf(sides, [p]))).join(', ')}`])]
  return `${goes.length === 0 ? '' : `. The same change of the draft also ${goes.join(' and ')}, which goes the same way`}${edit !== undefined && movers.has(edit) ? '. What is in the file now moves along if you take the draft' : ''}`
}
function clashOf(sides: Clashing, meeting: Meeting, wording: ProposedWording | undefined, edit: string | undefined): Found | undefined {
  const { hits, writes, opens } = meeting, goesAlong = edit !== undefined && movers.has(edit)
  const worst = Math.min(...hits.map((h) => rank[h.kind])), its = hits.filter((h) => rank[h.kind] === worst), [first] = its
  if (first === undefined) return undefined
  const { main, branch } = sides, { place, kind, other } = first, words = kind === 'meaning' && writes.length > 0 && !its.some((h) => writes.includes(h.place)) ? writes : its.map((h) => h.place), [at = place] = words
  return {
    place: `${kind === 'content' || kind === 'asked' ? '' : `${kind} `}${place}${its.length === 1 && writes.every((p) => p === place) && opens.length === 0 && !goesAlong ? '' : ` ${printOfContent([its.map((h) => h.place), writes, opens, goesAlong])}`}`, at, shownAt: namesOf(sides, words), why: `${whyOf(first)}${alsoIn(sides, meeting, words, edit)}`,
    sides: { choices: ['main', 'draft', ...(wording === undefined ? [] : ['both'] as const)], main: cellAt(main, at), draft: cellAt(branch, at), ...(wording === undefined ? {} : { merged: { state: 'typed', value: wording.text } }), ...changedBy(other) }, marks: [kind, ...its.map((h) => [main.file.markOf(h.place) ?? null, branch.file.markOf(h.place) ?? null])],
  }
}
const isSameOnBoth = ({ main, branch }: Clashing, { hits, writes }: Meeting): boolean =>
  writes.length > 0 && !hits.some((h) => h.kind === 'asked' || h.kind === 'total') && writes.every((place) => { const mark = main.file.markOf(place); return mark !== undefined && mark === branch.file.markOf(place) })
function lostOf(sides: Clashing, { edit, theirs, own }: Piece, { refusal }: Stopped, now: string): Found | undefined {
  const still = placesWritten(sides.branch, edit, now), places = still.length === 0 ? [...written(own)] : still, [place] = places
  if (refusal.refused === 'deleted' && edit.edit.startsWith('delete') && places.every((p) => sides.main.file.shownAt(p) === undefined)) return undefined
  return {
    place: `lost ${printOfContent(edit.recorded)}`, ...(place === undefined ? {} : { at: place }), shownAt: places.length === 0 ? 'A change that does not fit any more' : namesOf(sides, places), why: `What the draft did here does not fit any more. ${refusal.message}`,
    sides: { choices: ['main'], ...(place === undefined ? {} : { draft: cellAt(sides.branch, place) }), ...changedBy(theirs.at(-1)) }, marks: edit.edit,
  }
}

export interface Fitting { readonly pieces: readonly Piece[]; readonly agreed: ReadonlySet<Place>; readonly met: ReadonlySet<Place> }
export function whatFits(sides: Clashing, edits: readonly Piece[], asks: readonly Ask[], now: string, put: (found: Found) => string | undefined): Fitting {
  const met = new Set<Place>(), agreed = new Map<Place, readonly StoredEdit[]>()
  let pieces = edits
  for (;;) {
    const look = meetings(sides.main, pieces, asks, now), smaller = inSmallerPieces(sides.main, pieces, look), out = new Set<number>()
    if (smaller !== undefined) { pieces = smaller; continue }
    for (const meeting of look.met) {
      for (const { ask } of meeting.hits) if (ask !== undefined) met.add(ask.place)
      const wording = wordingIn(sides, meeting), found = isSameOnBoth(sides, meeting) ? undefined : clashOf(sides, meeting, wording, pieces[meeting.index]?.edit.edit), choice = found === undefined ? 'main' : put(found)
      if (choice === 'both' && wording !== undefined && found?.at !== undefined) agreed.set(found.at, wording.edits)
      if (choice === 'main' || choice === 'both') out.add(meeting.index)
    }
    const { stopped } = look, gone = stopped === undefined ? undefined : pieces[stopped.index], over = stopped === undefined ? undefined : fittedTo(sides.main, pieces, stopped, now)
    if (stopped !== undefined && over !== undefined) { pieces = pieces.flatMap((p, i) => (i === stopped.index ? [over] : out.has(i) ? [] : [p])); continue }
    if (stopped !== undefined && gone !== undefined) { const lost = lostOf(sides, gone, stopped, now); if (lost !== undefined) put(lost); out.add(stopped.index) }
    if (out.size === 0) return { pieces: [...pieces, ...[...agreed.values()].flat().map((edit): Piece => ({ edit, theirs: [], own: [] }))], met, agreed: new Set(agreed.keys()) }
    pieces = pieces.filter((_, i) => !out.has(i))
  }
}
const singly = 20
export function withRest(kind: string, all: readonly Found[]): readonly Found[] {
  const rest = all.slice(singly), [first] = rest
  if (first === undefined || rest.length === 1) return all
  const here = rest.filter((f) => f.sides.elsewhere === undefined), names = here.slice(0, 8).map((f) => f.shownAt).join(', ')
  return [...all.slice(0, singly), { place: `rest ${kind}`, shownAt: `${rest.length} more places${names === '' ? '' : `: ${names}${rest.length > 8 ? ' and others' : ''}`}`, why: first.why, sides: { choices: ['draft'], elsewhere: rest.flatMap((f) => f.sides.elsewhere ?? []), comesFrom: [...new Set(rest.flatMap((f) => f.sides.comesFrom ?? []))] }, rest, marks: rest.map(({ place, marks, sides }) => ({ place, marks, sides })) }]
}
const everything = (): ChangesAsked => ({ read: new Set(), most: Number.POSITIVE_INFINITY, each: true })
export function moversOf(main: HeldFile, changes: readonly Change[]): ReadonlyMap<string, Change> {
  const out = new Map<string, Change>()
  for (const c of changes) for (const place of [...placesOf(c.recorded.touched), ...main.file.changed(c.recorded, everything()).places.map((p) => p.place)]) out.set(place, c)
  return out
}
interface Label { readonly place: Place; readonly at: Place; readonly shownAt: string; readonly now: CellReply | undefined; readonly other: Change }
function labelsOver({ file }: HeldFile, meant: readonly Touch[], moved: readonly ChangedPlace[], changes: readonly Change[]): readonly Label[] {
  return meant.flatMap((touch) => {
    const other = changes.findLast((c) => file.clashes([touch], c.recorded.touched)), place = placeIn(touch), words = moved.filter((m) => typeof m.now?.value === 'string' && file.clashes([touch], [{ uses: m.place, what: 'meaning' }])), [first] = words, at = first?.place ?? place
    return other === undefined || place === undefined || at === undefined ? [] : [{ place, at, shownAt: first === undefined ? file.shownAt(place) ?? 'a label' : namesInShort(words.map((w) => w.shownAt)), now: first?.now, other }]
  })
}
interface NotDrafted { readonly place: Place; readonly shownAt: string; readonly says: string | undefined; readonly now: CellReply | undefined; readonly isGone: boolean }
const areasOf = ({ touched }: Recorded): readonly Place[] => [...new Set(touched.flatMap((t) => ('writes' in t && (t.what === 'content' || t.what === 'existence') ? [t.writes] : [])))]
const contentsIn = ({ file }: HeldFile, areas: readonly Place[]): ReadonlyMap<Place, string> => new Map(areas.flatMap((p) => [...file.contentIn(p)]))
const saidAt = ({ file }: HeldFile, place: Place): string | undefined => file.contentIn(place).get(place)
function notAsDrafted({ main, branch }: Clashing, tried: Recorded): readonly NotDrafted[] {
  const areas = areasOf(tried), drafted = contentsIn(branch, areas), merged = contentsIn(main, areas)
  return [...new Set([...merged.keys(), ...drafted.keys(), ...tried.edits.flatMap(main.file.cellsWritten)])].flatMap((place) => {
    const says = merged.get(place) ?? saidAt(main, place)
    return says === (drafted.get(place) ?? saidAt(branch, place)) ? [] : [{ place, says, isGone: main.file.shownAt(place) === undefined, shownAt: main.file.shownAt(place) ?? branch.file.shownAt(place) ?? 'a place that was deleted', now: cellAt(main, place) }]
  })
}
export function movedByBoth({ main, branch, context }: Clashing, { pieces: edits, agreed }: Pick<Fitting, 'pieces' | 'agreed'>, now: string, movers: ReadonlyMap<string, Change>): readonly Found[] {
  if (edits.every((e) => e.theirs.length === 0)) return []
  let meant: readonly Touch[] = []
  const changes = [...new Set(edits.flatMap((e) => e.theirs))], tried = main.file.accept(edits.map((e) => e.edit), { now, fresh: 'no' }, { meant: (touches) => { meant = touches; return undefined } }, 'undo')
  if ('refusal' in tried) return []
  const { places, errors } = main.file.changed(tried, everything()), labels = labelsOver(main, meant, places, changes), failing = errors.map(({ place, error }) => { const at = main.file.placeOf(place); return { shownAt: place, error, at, now: cellAt(main, at) } })
  const apart = notAsDrafted({ main, branch, context }, tried), after = contentsIn(main, areasOf(tried)), listed = new Set(places.map((p) => p.place))
  const unsettled = [...after].flatMap(([place, says]): readonly ChangedPlace[] => { const now = says.startsWith('=') && !listed.has(place) ? cellAt(main, place) : undefined; return now === undefined || now.state === 'calculated' ? [] : [{ place, shownAt: main.file.shownAt(place) ?? '', now, wrote: true }] })
  main.file.takeBack(tried)
  const gone = [...contentsIn(main, areasOf(tried)).keys()].filter((place) => branch.file.shownAt(place) === undefined && !after.has(place)), drafted = branch.asOf(0, () => new Set(gone.filter((place) => branch.file.shownAt(place) !== undefined)))
  const unseen = gone.filter((place) => !drafted.has(place))
  const odd = apart.filter(({ place, says, isGone }) => !agreed.has(place) && (isGone || says !== saidAt(main, place)))
  const shownApart = new Set<Place>([...odd.map((o) => o.place), ...agreed])
  const had = new Map(branch.after(0).flatMap((c) => branch.file.changed(c.recorded, everything()).errors.map((e) => [branch.file.placeOf(e.place), e.error])))
  const isNewResult = ({ place, now: merged }: ChangedPlace): boolean => { const drafted = cellAt(branch, place); return !shownApart.has(place) && drafted?.formula !== undefined && drafted.value !== merged?.value }
  const wrong = failing.filter((e) => had.get(e.at) !== e.error && cellAt(main, e.at)?.error !== e.error), failed = new Set(wrong.map((e) => e.at))
  const both = [...new Map([...places, ...unsettled].filter((c) => c.now !== undefined && !failed.has(c.place) && (c.wrote === undefined ? movers.has(c.place) : isNewResult(c))).map((c) => [c.place, c])).values()]
  const sidesOf = (place: Place | undefined, merged: CellReply | undefined): Sides => ({ choices: ['draft'], main: cellAt(main, place), draft: cellAt(branch, place), merged, ...changedBy(place === undefined ? undefined : movers.get(place)) })
  return [...withRest('labels', labels.map(({ place, at, shownAt, now: merged, other }) => ({ place: `label ${place}`, at, shownAt, why: `${other.byName} has put numbers under these words, in version ${other.revision}, and the merge changes what the words say`, sides: { ...sidesOf(at, merged), ...changedBy(other) }, marks: other.id }))),
    ...withRest('both', both.map((c) => ({ place: `result ${c.place}`, at: c.place, shownAt: main.file.shownAt(c.place) ?? c.shownAt, why: 'Both sides changed what this comes to', sides: sidesOf(c.place, c.now) }))),
    ...withRest('odd', odd.map((c) => ({ place: `odd ${c.place}`, at: c.place, shownAt: c.shownAt, why: c.isGone ? 'The draft wrote this where a row or a column is not there any more. It does not go in' : 'After the merge, this is neither what the file says now nor what the draft says', sides: sidesOf(c.place, c.now) }))),
    ...withRest('unseen', unseen.map((place) => ({ place: `unseen ${place}`, at: place, shownAt: main.file.shownAt(place) ?? 'a new place', why: 'This is new in the file, inside a place that the draft empties or takes away. It goes too', sides: sidesOf(place, undefined) }))),
    ...withRest('errors', wrong.map(({ at, shownAt, error, now: merged }) => ({ place: `error ${at ?? shownAt}`, ...(at === undefined ? {} : { at }), shownAt: (at === undefined ? undefined : main.file.shownAt(at)) ?? shownAt, why: 'After the merge, this has an error', sides: sidesOf(at, merged), marks: error })))]
}
