import { child, elementsOf, everyElement, textOf, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { StyleLayers } from '../model/style-sheet.ts'
import type { ParagraphFormat } from '../model/paragraph-format.ts'
import type { BlockId } from '../model/ids.ts'
import type { Making } from '../model/making.ts'
import type { RunFormat } from '../model/run-format.ts'
import type { Step } from '../model/steps.ts'
import type { Seat } from '../model/targets.ts'
import { idOf, valueOf } from '../model/tree.ts'
import type { CarriedFrom } from './carried.ts'
import type { Ask, Findings } from './findings.ts'
import { paragraphFields, runFields } from './property-fields.data.ts'
import { propertyChanges, sameFields, trackedMarks, type PropertyChange } from './properties.ts'
import { levelsSaid, type Vocabulary } from './vocabulary.ts'

export interface Anchored { readonly id: string; readonly at: string }
export interface Outcome { readonly steps: readonly Step[]; readonly asks: readonly Ask[]; readonly comments?: readonly Anchored[] }
export interface Planned { readonly about: BlockId | string; readonly run: (making: Making, now: DocReader) => Outcome | string; readonly apart?: true; readonly ownWords?: true; readonly leaves?: Crossing; readonly arrives?: Crossing }
export interface Crossing { readonly text: string; readonly path: string; readonly gave: readonly Element[]; readonly came: readonly Element[]; readonly seat: (now: DocReader) => Seat | undefined }
export interface Together { readonly parts: readonly Planned[] }
export type Plan = Planned | Together
export interface Comparison extends CarriedFrom, Pick<Findings, 'ask' | 'twin' | 'met' | 'look'> {
  readonly ids: { readonly next: () => string }
  readonly mine: DocReader
  readonly gave: DocReader
  readonly mineOf: ReadonlyMap<BlockId, BlockId>
  readonly joined: ReadonlyMap<BlockId, readonly BlockId[]>
  readonly words: Vocabulary
  readonly pointed: ReadonlySet<BlockId>
}
export interface Where { readonly gave: string; readonly came: string; readonly gaveInside: StyleLayers; readonly cameInside: StyleLayers }

export const plainer = ({ kerning, eastAsianFont, colour, ...rest }: RunFormat): RunFormat => ({ ...rest, kerning: kerning === undefined || kerning === 0 || kerning > rest.size ? undefined : 1, eastAsianFont: eastAsianFont === '' ? 'Times New Roman' : eastAsianFont, colour: colour === '#000000' ? undefined : colour })
export const plainerParagraph = ({ before, after, ...rest }: ParagraphFormat): ParagraphFormat => ({ ...rest, before: rest.beforeAuto ? 0 : before, after: rest.afterAuto ? 0 : after })
const styleOr = (doc: DocReader, kind: 'paragraph' | 'character' | 'table', id: string | undefined): string | undefined => doc.formatting.sheet.style(id)?.id ?? doc.formatting.sheet.standard(kind)?.id
export function sameStyle({ gave, came, words }: Comparison, kind: 'paragraph' | 'character' | 'table', before: string | undefined, after: string | undefined): boolean {
  const theirs = styleOr(came, kind, after), ours = styleOr(gave, kind, before)
  return (theirs === undefined ? undefined : words.styles.get(theirs)) === ours || (ours === undefined && came.formatting.sheet.style(theirs)?.standard === true)
}
const isNew = ({ came, words }: Comparison, id: string | undefined): boolean => words.newStyles.some((s) => s.id === came.formatting.sheet.style(id)?.id)
export interface Run { readonly run: Element | undefined; readonly paragraph: Element }
export function lookChanges(cmp: Comparison, where: Where, before: Run, after: Run): readonly PropertyChange[] {
  const a = child(before.run, 'w:rPr'), b = child(after.run, 'w:rPr')
  const wide = after.run !== undefined && /[\u2e80-\u9fff\uac00-\ud7af\uff00-\uffef]/.test([...everyElement(after.run)].map((e) => (e.name === 'w:t' ? textOf(e) : '')).join('')) && lookOf(cmp, 'gave', before, where.gaveInside).eastAsianFont !== lookOf(cmp, 'came', after, where.cameInside).eastAsianFont
  return propertyChanges(a, b, (name) => (name === 'w:rFonts' && wide ? false : name === 'w:rStyle' && sameStyle(cmp, 'character', valueOf(a, name), valueOf(b, name)) ? true : undefined), (name) => {
    const alike = (one: Run, other: Run, names: readonly (keyof RunFormat)[] | undefined): boolean | undefined => sameFields(lookOf(cmp, 'gave', one, where.gaveInside), lookOf(cmp, 'came', other, where.cameInside), names)
    if (name === 'w:rStyle') return isNew(cmp, valueOf(b, name)) && alike(before, after, seen)
    const same = alike(before, after, runFields.get(name))
    return same === true ? alike(bareRun(before), bareRun(after), runFields.get(name)) : same
  })
}
const onlyWith = (e: Element, holder: string, names: readonly string[]): Element => { const own = child(e, holder); return withChildren(e, own === undefined ? [] : [withChildren(own, elementsOf(own).filter((c) => names.includes(c.name)))]) }
const bareRun = ({ run, paragraph }: Run): Run => ({ run: run === undefined ? undefined : onlyWith(run, 'w:rPr', ['w:rStyle']), paragraph })
const bareParagraph = (p: Element): Element => onlyWith(p, 'w:pPr', ['w:pStyle', 'w:numPr'])
const seen = ['font', 'size', 'bold', 'italic', 'colour', 'underline', 'caps', 'smallCaps', 'strike', 'raised', 'fill', 'highlight', 'hidden', 'spacing'] as const
export function lookOf(cmp: Comparison, side: 'gave' | 'came', { run, paragraph }: Run, inside: StyleLayers): RunFormat {
  return cmp.look(run, paragraph, inside, () => plainer(cmp[side].formatting.run(run, paragraph, inside)))
}
export function settingChanges(cmp: Comparison, where: Where, g: Element, c: Element): readonly PropertyChange[] {
  const a = child(g, 'w:pPr'), b = child(c, 'w:pPr'), looks = (one: Element, other: Element) => [plainerParagraph(cmp.gave.formatting.paragraph(one, where.gaveInside)), plainerParagraph(cmp.came.formatting.paragraph(other, where.cameInside))] as const, [before, after] = looks(g, c)
  const listed = (list: { readonly list: string; readonly level: number } | undefined, names: ReadonlyMap<string, string>): string => (list === undefined ? '' : `${names.get(list.list) ?? list.list}/${list.level}`)
  const section = child(b, 'w:sectPr'), broken: readonly PropertyChange[] = (child(a, 'w:sectPr') === undefined) === (section === undefined) ? [] : [{ name: 'w:sectPr', to: section }]
  return [...broken, ...propertyChanges(a, b, (name) => (name === 'w:pStyle' ? sameStyle(cmp, 'paragraph', valueOf(a, name), valueOf(b, name)) : name === 'w:numPr' ? listed(before.list, cmp.words.givenLists) === listed(after.list, cmp.words.lists) || sameLabel(cmp, g, c) : undefined), (name) => { const same = sameFields(before, after, paragraphFields.get(name)); return same === true ? sameFields(...looks(bareParagraph(g), bareParagraph(c)), paragraphFields.get(name)) : same })]
}
function sameLabel({ gave, came }: Comparison, g: Element, c: Element): boolean {
  const a = gave.label(idOf(g) ?? gave.body.id), b = came.label(idOf(c) ?? came.body.id)
  return a !== undefined && b !== undefined && a.text === b.text && a.depth === b.depth && levelsSaid(gave, a.list)[a.depth] === levelsSaid(came, b.list)[b.depth]
}
export function markChanges(cmp: Comparison, where: Where, g: Element, c: Element): readonly PropertyChange[] {
  const a = child(child(g, 'w:pPr'), 'w:rPr'), b = child(child(c, 'w:pPr'), 'w:rPr'), as = (e: Element | undefined): Element => ({ name: 'w:r', attributes: {}, children: e === undefined ? [] : [e] })
  const tracked = trackedMarks(a, b)
  const shows = cmp.gave.formatting.paragraph(g, where.gaveInside).list !== undefined || cmp.came.formatting.paragraph(c, where.cameInside).list !== undefined || cmp.gave.inline(g).text === ''
  return [...tracked, ...(shows ? lookChanges(cmp, where, { run: as(a), paragraph: g }, { run: as(b), paragraph: c }) : [])]
}
