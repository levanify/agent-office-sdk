import { placeFrom, type Place } from '@office/core'
import { elementsOf, everyElement, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { noteMarks } from './reached-stories.ts'
import type { Step } from './steps.ts'
import { idOf } from './tree.ts'

type Counts = ReadonlyMap<string, number>
interface Held { readonly names: Counts; readonly homes: ReadonlyMap<string, BlockId> }
const marks: ReadonlyMap<string, string> = new Map([...noteMarks].map(([note, mark]) => [mark, note]))
const linkTo: ReadonlySet<string> = new Set(['REF', 'PAGEREF', 'NOTEREF'])

const codesIn = (e: Element): readonly string[] => [...everyElement(e)].flatMap((x) => (x.name === 'w:fldSimple' ? [x.attributes['w:instr'] ?? ''] : x.name === 'w:instrText' ? [x.children.filter((c) => typeof c === 'string').join('')] : []))
export function bookmarksUsed(elements: readonly Element[]): ReadonlySet<string> {
  const out = new Set<string>()
  for (const e of elements) {
    for (const code of codesIn(e)) { const [name = '', to] = code.trim().split(/\s+/); if (to !== undefined && linkTo.has(name.toUpperCase())) out.add(to.replaceAll('"', '')) }
    for (const x of everyElement(e)) if (x.name === 'w:hyperlink' && x.attributes['w:anchor'] !== undefined) out.add(x.attributes['w:anchor'])
  }
  return out
}
function heldIn(elements: readonly Element[]): Held {
  const names = new Map<string, number>(), homes = new Map<string, BlockId>()
  const walk = (e: Element, home: BlockId | undefined): void => {
    const own = e.name === 'w:p' ? idOf(e) ?? home : home, note = marks.get(e.name), id = e.attributes['w:id'] ?? ''
    const name = note !== undefined ? `${note} ${id}` : e.name === 'w:headerReference' || e.name === 'w:footerReference' ? `edge ${e.attributes['r:id'] ?? ''}` : e.name === 'wp:docPr' ? `drawing ${e.attributes['id'] ?? ''}` : e.name === 'w:bookmarkStart' ? `bookmark ${e.attributes['w:name'] ?? ''}` : undefined
    if (name !== undefined) { names.set(name, (names.get(name) ?? 0) + 1); if (own !== undefined) homes.set(name, own) }
    for (const c of elementsOf(e)) walk(c, own)
  }
  for (const e of elements) walk(e, undefined)
  return { names, homes }
}
export const bookmarkPlace = (name: string): Place => placeFrom(`bookmark/${name}`)
function usersLeft(doc: DocReader, name: string): number {
  const [kind = '', id = ''] = name.split(' '), mark = noteMarks.get(kind)
  if (kind === 'edge') return doc.sections.reduce((sum, s) => sum + elementsOf(s.properties).filter((e) => (e.name === 'w:headerReference' || e.name === 'w:footerReference') && e.attributes['r:id'] === id).length, 0)
  return doc.paragraphs.reduce((sum, p) => sum + (doc.holds(p).notes ? doc.inline(p).pieces.filter((x) => x.node.name === mark && x.node.attributes['w:id'] === id).length : 0), 0)
}
function placeLost(doc: DocReader, name: string, home: BlockId | undefined): Place | undefined {
  const [kind = '', ...rest] = name.split(' '), id = rest.join(' ')
  if (kind === 'bookmark') return bookmarkPlace(id)
  if (kind === 'drawing') return home === undefined ? undefined : placeFrom(`${doc.placeOf(home)}/d${id}`)
  if (kind === 'edge') { const story = doc.story(doc.relation(doc.main, id)?.target ?? ''); return story === undefined ? undefined : placeFrom(story.id) }
  const note = doc.stories.flatMap((s) => (s.container.name === `${kind}s` ? s.blocks : [])).find((e) => e.attributes['w:id'] === id), own = note === undefined ? undefined : idOf(note)
  return own === undefined ? undefined : doc.placeOf(own)
}
export interface LostAndMade { readonly lost: readonly Place[]; readonly made: readonly Place[] }
export function lostAndMade(doc: DocReader, steps: readonly Step[]): LostAndMade {
  const before: Element[] = [], after: Element[] = []
  for (const step of steps) {
    if (step.kind === 'instead') { const now = doc.find(step.of); if (now !== undefined) before.push(now); after.push(doc.treeOf(step)) }
    if (step.kind === 'take') before.push(...step.ids.flatMap((id) => doc.find(id) ?? []))
    if (step.kind === 'put') after.push(...elementsOf(doc.treeOf(step)))
  }
  const had = heldIn(before), has = heldIn(after), fewer = [...had.names].filter(([name, count]) => count > (has.names.get(name) ?? 0))
  const lost = fewer.filter(([name, count]) => /^(bookmark|drawing) /.test(name) || usersLeft(doc, name) <= count - (has.names.get(name) ?? 0))
  return { lost: lost.flatMap(([name]) => placeLost(doc, name, had.homes.get(name)) ?? []), made: [...has.names.keys()].flatMap((name) => (name.startsWith('bookmark ') && !had.names.has(name) ? [bookmarkPlace(name.slice(9))] : [])) }
}
