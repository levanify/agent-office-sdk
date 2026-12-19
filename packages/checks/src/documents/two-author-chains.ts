import { OpenArtifact, type RawEdit, type Recorded } from '@office/core'
import { doc, readDocument, writeDocument, type Doc, type DocReader } from '@office/doc'
import { seededNumbers } from '@office/draw'
import { checkPackage, elementsOf, OfficePackage, withChildren, writeXml, type Element } from '@office/ooxml'
import { RandomEdits } from './random-edits.ts'
import { EditsAcrossParts, type EditSource } from './edits-across-parts.ts'
import { leftUnsaid } from './said-and-done.ts'
import { contextFrom, settling, type OpenDocument } from './sample-document.ts'
import { after, type Met } from './two-authors.ts'

export interface TwoRan { readonly both: number; readonly clashed: number; readonly undone: number; readonly kept: number; readonly wrong: string | undefined }
interface Seen { readonly part: string; readonly said: string }
const gathered = /\/(styles|numbering|settings|footnotes|endnotes)\.xml$/, opened = (bytes: Uint8Array): OpenDocument => new OpenArtifact<DocReader, Doc>(doc, bytes)
const inOneOrder = (path: string, tree: Element, alsoBlocks: boolean): Element => (gathered.test(path) || (alsoBlocks && tree.name === 'w:body') ? withChildren(tree, elementsOf(tree).toSorted((a, b) => (writeXml(a, false) < writeXml(b, false) ? -1 : 1))) : alsoBlocks && tree.name === 'w:document' ? withChildren(tree, elementsOf(tree).map((e) => inOneOrder(path, e, true))) : tree)
const listed = (all: readonly unknown[]): string => all.map((x) => JSON.stringify(x)).toSorted((a, b) => (a < b ? -1 : 1)).join('\n')
const seenIn = ({ reader }: OpenDocument, anyOrder: boolean): readonly Seen[] => [
  { part: 'title', said: reader.title }, { part: 'margin', said: [reader.margin.links, reader.margin.sources, reader.margin.comments.map((c) => ({ ...c, at: c.at.split(':')[0] }))].map(listed).join('\n') },
  ...reader.paths.toSorted((a, b) => (a < b ? -1 : 1)).map((path): Seen => { const tree = reader.tree(path); return { part: path, said: `${listed(reader.part(path)?.relations ?? [])}\n${tree === undefined ? '' : writeXml(inOneOrder(path, tree, anyOrder), false)}` } }),
]
export function whereTheyDiffer(a: OpenDocument, b: OpenDocument, anyOrder = false): string | undefined {
  const one = seenIn(a, anyOrder), two = seenIn(b, anyOrder), found = one.find((s) => two.find((t) => t.part === s.part)?.said !== s.said) ?? two.find((t) => !one.some((s) => s.part === t.part))
  if (found === undefined) return undefined
  const left = one.find((s) => s.part === found.part)?.said ?? 'nothing', right = two.find((t) => t.part === found.part)?.said ?? 'nothing'
  let i = 0
  while (i < left.length && left[i] === right[i]) i++
  return `${found.part}: ${left.slice(Math.max(0, i - 150), i + 250)}\n  and\n${right.slice(Math.max(0, i - 150), i + 250)}`
}
export const faultsIn = (file: OpenDocument): string | undefined => { const faults = checkPackage(OfficePackage.open(writeDocument(file.reader).bytes)); return faults.length === 0 ? undefined : faults.slice(0, 3).map((f) => JSON.stringify(f)).join('\n') }
const back = (file: OpenDocument, mine: Recorded, since: Recorded): boolean => !file.clashes(mine.touched, since.touched) && !('refusal' in file.accept(mine.undo, settling, {}, 'undo'))

export type Kind = 'usual' | 'across parts' | 'through files'
const sourceOf = (kind: Kind, seed: number): EditSource => (kind === 'usual' ? new RandomEdits(seededNumbers(seed)) : new EditsAcrossParts(seededNumbers(seed)))
const between = (kind: Kind, file: OpenDocument): Uint8Array => (kind === 'through files' ? doc.save(readDocument(writeDocument(file.reader).bytes, file.reader.title).doc) : file.save())
function unsaid(start: Uint8Array, change: Recorded): string | undefined {
  const file = opened(start), before = doc.open(start)
  file.replay(change)
  const found = leftUnsaid(before, file.reader, change)
  return found.length === 0 ? undefined : `${found.slice(0, 5).join(', ')}, and its places do not say so: ${JSON.stringify(change.touched).slice(0, 600)}`
}

export function runTwoAuthors(seed: number, length: number, start: Uint8Array, kind: Kind = 'usual'): TwoRan {
  const random = sourceOf(kind, seed), a = contextFrom(`a${seed}x`), b = contextFrom(`b${seed}x`)
  let last = start, both = 0, clashed = 0, undone = 0, kept = 0
  for (let i = 0; i < length; i++) {
    const edits: readonly [RawEdit, RawEdit] = [random.step(doc.open(last)), random.step(doc.open(last))], [mine, theirs] = [opened(last).request([edits[0]], a, settling), opened(last).request([edits[1]], b, settling)]
    const wrong = (why: string): TwoRan => ({ both, clashed, undone, kept, wrong: `${why}\n${edits.map((e) => JSON.stringify(e)).join('\n')}` })
    if ('refusal' in mine || 'refusal' in theirs) { if (!('refusal' in mine)) { const file = opened(last); file.replay(mine); last = between(kind, file) } continue }
    const silent = unsaid(last, mine) ?? unsaid(last, theirs)
    if (silent !== undefined) return wrong(silent)
    const one: Met = after(last, mine, theirs), other: Met = after(last, theirs, mine)
    if (one.kind !== 'both' || other.kind !== 'both') {
      const goneUnderIt = edits.some((e) => e.edit === 'addComment') && [one, other].some((m) => m.kind === 'refused' && m.reason === 'changed_since')
      if ((one.kind === 'both' || other.kind === 'both') && !goneUnderIt) return wrong(`In one order ${one.kind}${one.kind === 'refused' ? ` ${one.reason}` : ''}, in the other ${other.kind}${other.kind === 'refused' ? ` ${other.reason}` : ''}`)
      clashed++
      continue
    }
    both++
    const differs = whereTheyDiffer(one.file, other.file), faults = faultsIn(one.file) ?? faultsIn(other.file)
    if (differs !== undefined) return wrong(`The two orders end differently. ${differs}`)
    if (faults !== undefined) return wrong(`The file has faults: ${faults}`)
    const before = last
    const changed = opened(one.file.save()), theirsOnly = opened(before)
    theirsOnly.replay(theirs)
    last = between(kind, one.file)
    if (!back(changed, mine, one.second)) { kept++; continue }
    undone++
    const left = whereTheyDiffer(changed, theirsOnly, true), holes = faultsIn(changed)
    if (left !== undefined) return wrong(`Taking back the first leaves something else than the second alone. ${left}`)
    if (holes !== undefined) return wrong(`Taking back the first leaves faults: ${holes}`)
  }
  return { both, clashed, undone, kept, wrong: undefined }
}

const usesOf = ({ touched }: Recorded, what: string): readonly string[] => touched.flatMap((t) => ('uses' in t && t.what === what ? [t.uses] : []))
const standsOn = (later: Recorded, earlier: Recorded): boolean => { const brought = new Set(usesOf(earlier, 'content')); return usesOf(later, 'existence').some((place) => brought.has(place)) }

export interface EarlierRan { readonly undone: number; readonly kept: number; readonly compared: number; readonly wrong: string | undefined }
export function runEarlierUndone(seed: number, length: number, start: Uint8Array, kind: Kind = 'usual'): EarlierRan {
  const random = sourceOf(kind, seed), context = contextFrom(`e${seed}x`), file = opened(start), done: { readonly edit: RawEdit; readonly recorded: Recorded; readonly before: Uint8Array }[] = []
  for (let i = 0; i < length; i++) {
    const edit = random.step(file.reader), before = file.save(), recorded = file.request([edit], context, settling)
    if (!('refusal' in recorded)) done.push({ edit, recorded, before })
  }
  const end = file.save()
  let undone = 0, kept = 0, compared = 0
  for (const [i, { recorded, before }] of done.entries()) {
    const later = done.slice(i + 1), wrong = (why: string): EarlierRan => ({ undone, kept, compared, wrong: `${why}\n${done.slice(i).map((d) => JSON.stringify(d.edit)).join('\n')}` }), changed = opened(end)
    if (later.some((l) => changed.clashes(recorded.touched, l.recorded.touched)) || 'refusal' in changed.accept(recorded.undo, settling, {}, 'undo')) { kept++; continue }
    undone++
    const faults = faultsIn(changed), without = opened(before), compares = !later.some((l) => standsOn(l.recorded, recorded)) && later.every((l) => !('refusal' in without.accept(l.recorded.edits, settling))), differs = compares ? whereTheyDiffer(changed, without, true) : undefined
    if (faults !== undefined) return wrong(`Taking back an earlier change leaves faults: ${faults}`)
    if (compares) compared++
    if (differs !== undefined) return wrong(`Taking back an earlier change leaves something else than the later ones alone. ${differs}`)
  }
  return { undone, kept, compared, wrong: undefined }
}
