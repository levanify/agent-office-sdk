import type { UserText } from '@office/core'
import { chartNumbers } from '@office/draw'
import type { Element } from '@office/ooxml'
import { picturesIn, readSpot, writeSpot, type Spot } from '../model/address.ts'
import { chartsRead } from '../model/charts.ts'
import { contentsIn } from '../model/contents.ts'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn } from '../model/flow.ts'
import { markOf, type BlockId } from '../model/ids.ts'
import { isLinkedControl } from '../model/inline.ts'
import { idOf } from '../model/tree.ts'

export interface Numbered { readonly at: UserText; readonly numbers: readonly string[] }
interface Said { readonly text: string; readonly from: number; readonly to: number }
const isYear = (text: string): boolean => /^(19|20)\d\d$/.test(text), tidy = (text: string): string => text.trim().replace(/(?<![.,(])[.,(]+$/, '').replace(/^[(]/, '')
export const numbersIn = (text: string): readonly Said[] =>
  [...text.matchAll(/(?<![\p{L}\p{N}.,_])[-\u2212+(]?\p{Sc}?\d[\d.,\u00a0\u202f']*(?:\s?(?:%|\p{Sc}|x\b|bps\b|bn\b|m\b|k\b))?(?![\p{L}\p{N}_])/gu)].map((m) => ({ text: tidy(m[0]), from: m.index, to: m.index + m[0].length })).filter((n) => /\d/.test(n.text) && !isYear(n.text))

function typedText(doc: DocReader, p: Element): string {
  return doc.inline(p).pieces.filter((x) => x.deleted === undefined).map((x) => (x.field !== undefined || x.controls.some(isLinkedControl) || x.kind !== 'text' ? ' '.repeat(x.text.length) : x.text)).join('')
}
function chartsIn(doc: DocReader, paragraph: Element, block: BlockId, cited: readonly Spot[]): readonly Numbered[] {
  const above = new Set(cited.length === 0 ? [] : doc.placeOf(block).split('/'))
  return picturesIn(doc, paragraph, block).filter((p) => p.chart).flatMap(({ number }) => {
    const at = writeSpot({ block, drawing: number })
    return doc.margin.links.some((l) => l.at === at) || cited.some((s) => above.has(s.block) && s.words === undefined && (s.drawing === undefined || s.drawing === number)) ? [] : [{ at, numbers: chartNumbers(chartsRead(doc), at) }]
  })
}
export function withoutSource(doc: DocReader): readonly Numbered[] {
  const cited = doc.margin.sources.flatMap((s): readonly Spot[] => { const spot = readSpot(s.at); return spot === undefined ? [] : [spot] }), contents = new Set(contentsIn(doc).flatMap((c) => c.field.paragraphs)), notes = doc.story(doc.related('footnotes') ?? '')?.blocks ?? []
  return [...paragraphsIn(doc.blocks.map((b) => b.element)), ...notes.flatMap((n) => [...paragraphsIn(n.children.filter((c) => typeof c !== 'string'))])].flatMap((p): readonly Numbered[] => {
    const id = idOf(p), found = id === undefined || contents.has(id) ? [] : numbersIn(typedText(doc, p)), charts = id === undefined ? [] : chartsIn(doc, p, id, cited)
    if (id === undefined || found.length === 0) return charts
    const above = new Set(cited.length === 0 ? [] : doc.placeOf(id).split('/')), here = cited.filter((s) => above.has(s.block)), mark = here.length === 0 ? '' : markOf(doc.inline(p).text)
    const open = found.filter((n) => !here.some((s) => s.drawing === undefined && (s.words === undefined || (s.words.was === mark && n.from >= s.words.from && n.to <= s.words.to))))
    return open.length === 0 ? charts : [{ at: writeSpot({ block: id }), numbers: open.map((n) => n.text) }, ...charts]
  })
}
