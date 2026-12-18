import { writeXml, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { rowsOf } from '../model/flow.ts'
import type { BlockId } from '../model/ids.ts'
import { keyOf } from '../model/steps.ts'
import { columnLetters, seatsOf } from '../model/table-grid.ts'
import { idOf, sameTree } from '../model/tree.ts'
import { kindOfParagraph, shorter, styleOfParagraph, styleSaid, textInside, textOfBlock } from './block-words.ts'
import { edgesIn, notesIn, type TextEntry } from './content.ts'
import { inPlace } from './in-place.ts'
import { hunksOf } from './word-changes.ts'

export interface Difference { readonly place: string; readonly textBefore?: string; readonly textAfter?: string }
interface Side { readonly doc: DocReader; readonly id: BlockId; readonly element: Element }
const longest = 2_000
const cut = (text: string): string => (text.length > longest ? `${text.slice(0, longest)}...` : text)
const worded = (place: string, before: string, after: string): readonly Difference[] => hunksOf(before, after).map((h) => ({ place, textBefore: cut(h.before), textAfter: cut(h.after) }))

function ofParagraph(place: string, a: Side, b: Side): readonly Difference[] {
  if (sameTree(a.element, b.element)) return []
  const was = textOfBlock(a.doc, a.element), is = textOfBlock(b.doc, b.element), look = [styleOfParagraph(a.doc, a.element), styleOfParagraph(b.doc, b.element)] as const, kind = [kindOfParagraph(a.doc, a.id, a.element), kindOfParagraph(b.doc, b.id, b.element)] as const
  const found = [...(was === is ? [] : worded(place, was, is)), ...(look[0] === look[1] ? kind[0] === kind[1] || /numbered|list item/.test(kind[0]) && /numbered|list item/.test(kind[1]) ? [] : [{ place, textBefore: `A ${kind[0]}`, textAfter: `A ${kind[1]}` }] : [{ place, textBefore: `Style ${look[0]}`, textAfter: `Style ${look[1]}` }])]
  return found.length > 0 ? found : [{ place, textAfter: 'Looks different' }]
}
function cellsIn({ doc, element }: Side): ReadonlyMap<string, { readonly seat: string; readonly text: string }> {
  return new Map(rowsOf(element).flatMap((row, i) => seatsOf(row, i).map((s) => [idOf(s.cell) ?? '', { seat: `${columnLetters(s.column)}${i + 1}`, text: textInside(doc, s.cell) }] as const)))
}
function ofTable(place: string, a: Side, b: Side): readonly Difference[] {
  if (sameTree(a.element, b.element)) return []
  const before = cellsIn(a), after = cellsIn(b), found: Difference[] = []
  for (const key of new Set([...before.keys(), ...after.keys()])) {
    const x = before.get(key), y = after.get(key)
    if (x?.text !== y?.text) found.push({ place: `${place} ${y?.seat ?? x?.seat ?? ''}`, ...(x === undefined ? {} : { textBefore: cut(x.text) }), ...(y === undefined ? {} : { textAfter: cut(y.text) }) })
  }
  return found.length > 0 ? found : [{ place, textAfter: 'Looks different' }]
}
function ofBlocks(before: DocReader, after: DocReader): readonly Difference[] {
  const old = new Map(before.blocks.map((b) => [b.id, b])), here = new Set(after.blocks.map((b) => b.id)), said = (doc: DocReader, e: Element): string => { const text = cut(textOfBlock(doc, e)); return text.trim() === '' ? 'An empty paragraph' : text }
  const stay = after.blocks.filter((b) => old.has(b.id)).map((b) => before.blockAt(b.id) ?? 0), still = inPlace(stay), moved = new Set(after.blocks.filter((b) => old.has(b.id)).filter((_, i) => !still.has(i)).map((b) => b.id))
  return [
    ...before.blocks.filter((b) => !here.has(b.id)).map((b) => ({ place: `${b.kind} ${b.number}`, textBefore: said(before, b.element) })),
    ...after.blocks.flatMap((b): readonly Difference[] => {
      const was = old.get(b.id), place = `${b.kind} ${b.number}`
      if (was === undefined) return [{ place, textAfter: said(after, b.element) }]
      const a: Side = { doc: before, id: b.id, element: was.element }, now: Side = { doc: after, id: b.id, element: b.element }
      return [...(moved.has(b.id) ? [{ place, textBefore: `Was ${was.kind} ${was.number}`, textAfter: `Moved here: ${shorter(said(after, b.element))}` }] : []), ...(b.kind === 'table' && was.kind === 'table' ? ofTable(place, a, now) : ofParagraph(place, a, now))]
    }),
  ]
}
function ofEntries(before: readonly TextEntry[], after: readonly TextEntry[], name: (e: TextEntry) => string): readonly Difference[] {
  const old = new Map(before.map((e) => [e.id, e])), here = new Set(after.map((e) => e.id))
  return [...before.filter((e) => !here.has(e.id)).map((e) => ({ place: name(e), textBefore: cut(e.text) })), ...after.flatMap((e) => { const was = old.get(e.id); return was === undefined ? [{ place: name(e), textAfter: cut(e.text) }] : was.text === e.text ? [] : worded(name(e), was.text, e.text) })]
}
function ofStyles(before: DocReader, after: DocReader): readonly Difference[] {
  const slots = (doc: DocReader): ReadonlyMap<string, Element> => new Map(doc.formatting.sheet.all.map((s) => [keyOf(s.element), s.element])), old = slots(before), name = (doc: DocReader, e: Element): string => styleSaid(doc.formatting.sheet.all.find((s) => s.element === e)?.name ?? '')
  return [...slots(after)].flatMap(([key, e]) => { const was = old.get(key); return was === undefined ? [{ place: `the style ${name(after, e)}`, textAfter: 'A new style' }] : writeXml(was, false) === writeXml(e, false) ? [] : [{ place: `the style ${name(after, e)}`, textAfter: 'Looks different' }] })
}
const ofSections = (before: DocReader, after: DocReader): readonly Difference[] => after.sections.flatMap((s) => { const was = before.sections.find((x) => x.id === s.id); return was === undefined || sameTree(was.properties, s.properties) ? [] : [{ place: `section ${s.number}`, textAfter: 'The pages are set up differently' }] })

export function differences(before: DocReader, after: DocReader): readonly Difference[] {
  const edge = (e: TextEntry): string => `a ${e.kind}`, title = before.title === after.title ? [] : [{ place: 'the title', textBefore: before.title, textAfter: after.title }]
  return [...title, ...ofBlocks(before, after), ...ofEntries(notesIn(before), notesIn(after), (e) => e.place), ...ofEntries(edgesIn(before), edgesIn(after), edge), ...ofSections(before, after), ...ofStyles(before, after)]
}
