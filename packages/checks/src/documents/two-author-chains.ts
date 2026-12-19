import type { RawEdit, Recorded } from '@office/core'
import { doc, readDocument, writeDocument } from '@office/doc'
import { checkPackage, elementsOf, everyElement, OfficePackage, withChildren, writeXml, type Element } from '@office/ooxml'
import { turnsFrom, type Turns } from '../long-runs/turns.ts'
import { RandomEdits } from './random-edits.ts'
import { EditsAcrossParts, type EditSource } from './edits-across-parts.ts'
import { leftUnsaid } from './said-and-done.ts'
import { contentsStand, withoutContents, writesLines } from './contents-stand.ts'
import { numbersStand, withoutNumbers } from './numbers-stand.ts'
import { contextFrom, openedFrom, settling, type OpenDocument } from './sample-document.ts'
import { after, type Met } from './two-authors.ts'

export interface TwoRan { readonly both: number; readonly clashed: number; readonly undone: number; readonly kept: number; readonly wrong: string | undefined }
interface Seen { readonly part: string; readonly said: string }
const places: ReadonlySet<string> = new Set(['w:body', 'w:hdr', 'w:ftr', 'w:footnote', 'w:endnote', 'w:tc', 'w:sdtContent']), gathered = /\/(styles|numbering|settings|footnotes|endnotes)\.xml$/, opened = openedFrom
const sorted = (e: Element): Element => withChildren(e, elementsOf(e).toSorted((a, b) => (writeXml(a, false) < writeXml(b, false) ? -1 : 1)))
const blocksSorted = (e: Element): Element => { if (e.name === 'w:p') return e
  const inner = withChildren(e, e.children.map((c) => (typeof c === 'string' ? c : blocksSorted(c)))); return places.has(e.name) ? sorted(inner) : inner }
const inOneOrder = (path: string, tree: Element, alsoBlocks: boolean): Element => { const same = alsoBlocks ? blocksSorted(tree) : tree; return gathered.test(path) ? sorted(same) : same }
const listed = (all: readonly unknown[]): string => all.map((x) => JSON.stringify(x)).toSorted((a, b) => (a < b ? -1 : 1)).join('\n')
const orderOf = ({ reader }: OpenDocument): string => reader.stories.flatMap((s) => [...everyElement(withoutContents(s.container))].flatMap((e) => e.attributes['k'] ?? [])).join()
const seenIn = ({ reader }: OpenDocument, anyOrder: boolean, numbers = true): readonly Seen[] => [
  { part: 'title', said: reader.title }, { part: 'margin', said: [reader.margin.links, reader.margin.sources, reader.margin.comments.map((c) => ({ ...c, at: c.at.split(':')[0] }))].map(listed).join('\n') },
  ...reader.paths.toSorted((a, b) => (a < b ? -1 : 1)).map((path): Seen => { const tree = reader.tree(path); return { part: path, said: `${listed(reader.part(path)?.relations ?? [])}\n${tree === undefined ? '' : writeXml(inOneOrder(path, anyOrder ? withoutContents(numbers ? tree : withoutNumbers(tree)) : tree, anyOrder), false)}` } }),
]
export function whereTheyDiffer(a: OpenDocument, b: OpenDocument, anyOrder = false): string | undefined {
  const numbers = !anyOrder || orderOf(a) === orderOf(b), one = seenIn(a, anyOrder, numbers), two = seenIn(b, anyOrder, numbers), found = one.find((s) => two.find((t) => t.part === s.part)?.said !== s.said) ?? two.find((t) => !one.some((s) => s.part === t.part))
  if (found === undefined) return undefined
  const left = one.find((s) => s.part === found.part)?.said ?? 'nothing', right = two.find((t) => t.part === found.part)?.said ?? 'nothing'
  let i = 0
  while (i < left.length && left[i] === right[i]) i++
  return `${found.part}: ${left.slice(Math.max(0, i - 150), i + 250)}\n  and\n${right.slice(Math.max(0, i - 150), i + 250)}`
}
export const faultsIn = (file: OpenDocument): string | undefined => { const faults = checkPackage(OfficePackage.open(writeDocument(file.reader).bytes)); return faults.length === 0 ? undefined : faults.slice(0, 3).map((f) => JSON.stringify(f)).join('\n') }
const back = (file: OpenDocument, mine: Recorded, since: Recorded): boolean => !file.clashes(mine.touched, since.touched) && !('refusal' in file.accept(mine.undo, settling, {}, 'undo'))

export type Kind = 'usual' | 'across parts' | 'through files'
const sourceOf = (kind: Kind, { next }: Turns): EditSource => (kind === 'usual' ? new RandomEdits(next) : new EditsAcrossParts(next))
const between = (kind: Kind, file: OpenDocument): Uint8Array => (kind === 'through files' ? doc.save(readDocument(writeDocument(file.reader).bytes, file.reader.title).doc) : file.save())
function unsaid(start: Uint8Array, change: Recorded): string | undefined {
  const found = leftUnsaid(start, change)
  return found.length === 0 ? undefined : `${found.slice(0, 5).join(', ')}, and its places do not say so: ${JSON.stringify(change.touched).slice(0, 600)}`
}

export function runTwoAuthors(from: Turns | number, length: number, start: Uint8Array, kind: Kind = 'usual'): TwoRan {
  const turns = turnsFrom(from), random = sourceOf(kind, turns), a = contextFrom(`a${turns.seed}x`), b = contextFrom(`b${turns.seed}x`)
  let last = start, both = 0, clashed = 0, undone = 0, kept = 0
  for (const _ of turns.steps(length)) {
    const edits: readonly [RawEdit, RawEdit] = [random.step(doc.open(last)), random.step(doc.open(last))], [mine, theirs] = [opened(last).request([edits[0]], a, settling), opened(last).request([edits[1]], b, settling)]
    for (const edit of edits) turns.say(JSON.stringify(edit))
    const wrong = (why: string): TwoRan => ({ both, clashed, undone, kept, wrong: `${why}\n${edits.map((e) => JSON.stringify(e)).join('\n')}` })
    if ('refusal' in mine || 'refusal' in theirs) { if (!('refusal' in mine)) { const file = opened(last); file.replay(mine); last = between(kind, file) } continue }
    const silent = unsaid(last, mine) ?? unsaid(last, theirs)
    if (silent !== undefined) return wrong(silent)
    const one: Met = after(last, mine, theirs), other: Met = after(last, theirs, mine)
    if (one.kind !== 'both' || other.kind !== 'both') {
      const onLine = [mine, theirs].some((m, i) => edits[i]?.edit === 'addComment' && writesLines(opened(last), m))
      const goneUnderIt = edits.some((e) => e.edit === 'addComment') && [one, other].some((m) => m.kind === 'refused' && (m.reason === 'changed_since' || (onLine && m.reason === 'deleted')))
      if ((one.kind === 'both' || other.kind === 'both') && !goneUnderIt) return wrong(`In one order ${one.kind}${one.kind === 'refused' ? ` ${one.reason}` : ''}, in the other ${other.kind}${other.kind === 'refused' ? ` ${other.reason}` : ''}`)
      clashed++
      continue
    }
    both++
    const differs = whereTheyDiffer(one.file, other.file), faults = faultsIn(one.file) ?? faultsIn(other.file)
    if (differs !== undefined) return wrong(`The two orders end differently. ${differs}`)
    if (faults !== undefined) return wrong(`The file has faults: ${faults}`)
    const before = last, changed = opened(one.file.save()), theirsOnly = opened(before), stood = contentsStand(theirsOnly) === true && ![mine, theirs].some((m) => writesLines(theirsOnly, m))
    if (stood && contentsStand(one.file) === false) return wrong('The table of contents does not say what the headings say')
    theirsOnly.replay(theirs)
    last = between(kind, one.file)
    if (!back(changed, mine, one.second)) { kept++; continue }
    undone++
    const left = whereTheyDiffer(changed, theirsOnly, true), holes = faultsIn(changed)
    if (numbersStand(theirsOnly) && !numbersStand(changed)) return wrong('After taking back the first, the numbers do not count on')
    if (left !== undefined) return wrong(`Taking back the first leaves something else than the second alone. ${left}`)
    if (stood && contentsStand(changed) === false) return wrong('After taking back the first, the table of contents does not say what the headings say')
    if (holes !== undefined) return wrong(`Taking back the first leaves faults: ${holes}`)
  }
  return { both, clashed, undone, kept, wrong: undefined }
}

const usesOf = ({ touched }: Recorded, what: string): readonly string[] => touched.flatMap((t) => ('uses' in t && t.what === what ? [t.uses] : []))
const stylesMade = ({ touched }: Recorded, before: Uint8Array): readonly string[] => { const { sheet } = doc.open(before).formatting; return touched.flatMap((t) => ('writes' in t && t.writes.startsWith('style/') && sheet.style(t.writes.slice('style/'.length)) === undefined ? [t.writes] : [])) }
const standsOn = (later: Recorded, earlier: Recorded, before: Uint8Array): boolean => { const brought = new Set<string>([...usesOf(earlier, 'content'), ...stylesMade(earlier, before)]); return usesOf(later, 'existence').some((place) => brought.has(place)) }

export interface EarlierRan { readonly undone: number; readonly kept: number; readonly compared: number; readonly wrong: string | undefined }
export function runEarlierUndone(from: Turns | number, length: number, start: Uint8Array, kind: Kind = 'usual'): EarlierRan {
  const turns = turnsFrom(from), random = sourceOf(kind, turns), context = contextFrom(`e${turns.seed}x`), file = opened(start), done: { readonly edit: RawEdit; readonly recorded: Recorded; readonly before: Uint8Array }[] = []
  for (const _ of turns.steps(length)) {
    const edit = random.step(file.reader)
    turns.say(JSON.stringify(edit))
    const before = file.save(), recorded = file.request([edit], context, settling)
    if (!('refusal' in recorded)) done.push({ edit, recorded, before })
  }
  const end = file.save()
  let undone = 0, kept = 0, compared = 0
  for (const [i, { recorded, before }] of done.entries()) {
    const later = done.slice(i + 1), wrong = (why: string): EarlierRan => ({ undone, kept, compared, wrong: `${why}\n${done.slice(i).map((d) => JSON.stringify(d.edit)).join('\n')}` }), changed = opened(end)
    if (later.some((l) => changed.clashes(recorded.touched, l.recorded.touched)) || 'refusal' in changed.accept(recorded.undo, settling, {}, 'undo')) { kept++; continue }
    undone++
    const faults = faultsIn(changed), without = opened(before), compares = !later.some((l) => standsOn(l.recorded, recorded, before)) && later.every((l) => !('refusal' in without.accept(l.recorded.edits, settling))), differs = compares ? whereTheyDiffer(changed, without, true) : undefined
    if (faults !== undefined) return wrong(`Taking back an earlier change leaves faults: ${faults}`)
    if (compares) compared++
    if (numbersStand(opened(end)) && !numbersStand(changed)) return wrong('After taking back an earlier change, the numbers do not count on')
    if (differs !== undefined) return wrong(`Taking back an earlier change leaves something else than the later ones alone. ${differs}`)
  }
  return { undone, kept, compared, wrong: undefined }
}
