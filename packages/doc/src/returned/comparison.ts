import type { Place } from '@office/core'
import { child, type Element } from '@office/ooxml'
import type { Doc, DocReader } from '../model/doc.ts'
import type { StyleLayers } from '../model/style-sheet.ts'
import type { BlockId } from '../model/ids.ts'
import type { Making } from '../model/making.ts'
import type { RunFormat } from '../model/run-format.ts'
import type { Step } from '../model/steps.ts'
import { valueOf } from '../model/tree.ts'
import type { CarriedFrom } from './carried.ts'
import { paragraphFields, runFields } from './property-fields.data.ts'
import { propertyChanges, saidBy, sameFields, signed, type PropertyChange } from './properties.ts'
import type { Vocabulary } from './vocabulary.ts'

export interface Ask { readonly place: Place; readonly why: string }
export interface Anchored { readonly id: string; readonly at: string }
export interface Outcome { readonly steps: readonly Step[]; readonly asks: readonly Ask[]; readonly comments?: readonly Anchored[] }
export interface Planned { readonly about: string; readonly run: (making: Making, now: Doc) => Outcome | undefined }
export interface Comparison extends CarriedFrom {
  readonly mine: DocReader
  readonly gave: DocReader
  readonly mineOf: ReadonlyMap<BlockId, BlockId>
  readonly words: Vocabulary
  readonly twin: (id: BlockId) => void
  readonly ask: (ask: Ask) => void
  readonly edges: ReadonlyMap<string, string>
}
export interface Where { readonly gave: string; readonly came: string; readonly gaveInside: StyleLayers; readonly cameInside: StyleLayers }

const plainer = ({ kerning, eastAsianFont, colour, ...rest }: RunFormat): RunFormat => ({ ...rest, kerning: kerning === 0 ? undefined : kerning, eastAsianFont: eastAsianFont === '' ? 'Times New Roman' : eastAsianFont, colour: colour === '#000000' ? undefined : colour })
const styleOr = (doc: DocReader, kind: 'paragraph' | 'character' | 'table', id: string | undefined): string | undefined => doc.formatting.sheet.style(id)?.id ?? doc.formatting.sheet.standard(kind)?.id
export function sameStyle({ gave, came, words }: Comparison, kind: 'paragraph' | 'character' | 'table', before: string | undefined, after: string | undefined): boolean {
  const theirs = styleOr(came, kind, after), ours = styleOr(gave, kind, before)
  return (theirs === undefined ? undefined : words.styles.get(theirs)) === ours
}
export interface Run { readonly run: Element | undefined; readonly paragraph: Element }
export function lookChanges(cmp: Comparison, where: Where, before: Run, after: Run): readonly PropertyChange[] {
  const a = child(before.run, 'w:rPr'), b = child(after.run, 'w:rPr')
  return propertyChanges(a, b, (name) => (name === 'w:rStyle' ? sameStyle(cmp, 'character', valueOf(a, name), valueOf(b, name)) : undefined), (name) => sameFields(lookOf(cmp.gave, before, where.gaveInside), lookOf(cmp.came, after, where.cameInside), runFields.get(name)))
}
const looks = new WeakMap<Element, { readonly paragraph: Element; readonly inside: StyleLayers; readonly look: RunFormat }>()
export function lookOf(doc: DocReader, { run, paragraph }: Run, inside: StyleLayers): RunFormat {
  const known = run === undefined ? undefined : looks.get(run)
  if (known?.paragraph === paragraph && known.inside === inside) return known.look
  const look = plainer(doc.formatting.run(run, paragraph, inside))
  if (run !== undefined) looks.set(run, { paragraph, inside, look })
  return look
}
export function settingChanges(cmp: Comparison, where: Where, g: Element, c: Element): readonly PropertyChange[] {
  const a = child(g, 'w:pPr'), b = child(c, 'w:pPr'), before = cmp.gave.formatting.paragraph(g, where.gaveInside), after = cmp.came.formatting.paragraph(c, where.cameInside)
  const listed = (list: { readonly list: string; readonly level: number } | undefined, names: ReadonlyMap<string, string>): string => (list === undefined ? '' : `${names.get(list.list) ?? list.list}/${list.level}`)
  return propertyChanges(a, b, (name) => (name === 'w:pStyle' ? sameStyle(cmp, 'paragraph', valueOf(a, name), valueOf(b, name)) : name === 'w:numPr' ? listed(before.list, cmp.words.givenLists) === listed(after.list, cmp.words.lists) : undefined), (name) => sameFields(before, after, paragraphFields.get(name)))
}
const markNames = ['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo'] as const
export function markChanges(cmp: Comparison, where: Where, g: Element, c: Element): readonly PropertyChange[] {
  const a = child(child(g, 'w:pPr'), 'w:rPr'), b = child(child(c, 'w:pPr'), 'w:rPr'), as = (e: Element | undefined): Element => ({ name: 'w:r', attributes: {}, children: e === undefined ? [] : [e] })
  const tracked = markNames.flatMap((name): readonly PropertyChange[] => (signed(child(a, name)) === signed(child(b, name)) ? [] : [{ name, to: child(b, name) }]))
  const shows = cmp.gave.formatting.paragraph(g, where.gaveInside).list !== undefined || cmp.gave.inline(g).text === ''
  return [...tracked, ...(shows ? lookChanges(cmp, where, { run: as(a), paragraph: g }, { run: as(b), paragraph: c }) : [])]
}
export { saidBy }
