import { child, childrenOf, elementsOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import { isStandardStyle } from '../model/document-names.ts'
import type { Formatting } from '../model/formatting.ts'
import { valueOf } from '../model/tree.ts'
import type { Uses } from '../model/shown-memory.ts'

export interface Kept { readonly styles: ReadonlySet<string>; readonly lists: ReadonlySet<string>; readonly counters: ReadonlySet<string>; readonly labels: ReadonlySet<string> }

const nameOf = (style: Element): string => valueOf(style, 'w:name') ?? style.attributes['w:styleId'] ?? ''
export function keptLooks(styles: Element | undefined, numbers: Element | undefined, { sheet }: Formatting, uses: Uses): Kept {
  const kept = new Set<string>(), lists = new Set<string>(uses.lists), counters = new Set<string>(), labels = new Set<string>(), nums = new Map(childrenOf(numbers, 'w:num').map((e) => [e.attributes['w:numId'] ?? '', e])), abstracts = new Map(childrenOf(numbers, 'w:abstractNum').map((e) => [e.attributes['w:abstractNumId'] ?? '', e]))
  const keep = (id: string | undefined): void => { for (const s of sheet.chain(id)) { kept.add(s.id); const list = valueOf(child(child(s.element, 'w:pPr'), 'w:numPr'), 'w:numId'); if (list !== undefined) lists.add(list) } }
  for (const e of childrenOf(styles, 'w:style')) if (isStandardStyle(nameOf(e)) || sheet.style(e.attributes['w:styleId'])?.standard === true) keep(e.attributes['w:styleId'])
  for (const id of uses.styles) keep(id)
  for (const id of lists) {
    const counter = valueOf(nums.get(id), 'w:abstractNumId'), abstract = abstracts.get(counter ?? ''), linked = valueOf(abstract, 'w:numStyleLink'), through = linked === undefined ? undefined : sheet.layers(linked).paragraph.list?.list
    if (counter === undefined) continue
    counters.add(counter)
    keep(linked)
    if (through !== undefined) lists.add(through)
    for (let level = 0; level < 9; level++) if (uses.labels.has(`${id}/${level}`)) { labels.add(`${counter}/${level}`); if (through !== undefined) labels.add(`${valueOf(nums.get(through), 'w:abstractNumId') ?? ''}/${level}`) }
  }
  return { styles: kept, lists, counters, labels }
}

const namesStyle: ReadonlySet<string> = new Set(['w:next', 'w:link', 'w:pStyle', 'w:styleLink', 'w:numStyleLink'])
const only = (e: Element, stays: (c: Element) => boolean): Element => { const children = e.children.filter((c) => typeof c === 'string' || stays(c)); return children.length === e.children.length ? e : withChildren(e, children) }
const known = ({ styles }: Kept) => (c: Element): boolean => !namesStyle.has(c.name) || styles.has(c.attributes['w:val'] ?? '')
export const shownStyles = (root: Element, kept: Kept): Element => withChildren(root, elementsOf(root).filter((e) => e.name !== 'w:style' || kept.styles.has(e.attributes['w:styleId'] ?? '')).map((e) => only(e, known(kept))))

const signsOnly = (text: string): string => text.replaceAll(/%[1-9]|[\p{L}\p{N}]/gu, (said) => (said.startsWith('%') ? said : ''))
function shownLevel(level: Element, isSeen: boolean, kept: Kept): Element {
  const text = child(level, 'w:lvlText'), said = text?.attributes['w:val'] ?? '', bullet = valueOf(level, 'w:numFmt') === 'bullet' && said.length === 1, next = isSeen || bullet ? said : signsOnly(said)
  return only(next === said || text === undefined ? level : withChildren(level, level.children.map((c) => (c === text ? withAttributes(text, { 'w:val': next }) : c))), known(kept))
}
export function shownNumbering(root: Element, kept: Kept): Element {
  const pictures = new Set<string>()
  const levels = (holder: Element, counter: string): Element => withChildren(holder, elementsOf(holder).filter(known(kept)).map((c) => {
    const seen = kept.labels.has(`${counter}/${c.attributes['w:ilvl'] ?? '0'}`)
    if (c.name === 'w:lvlOverride') { const level = child(c, 'w:lvl'); return level === undefined ? c : withChildren(c, c.children.map((x) => (x === level ? shownLevel(level, seen, kept) : x))) }
    return c.name === 'w:lvl' ? shownLevel(c, seen, kept) : c
  }).filter((c) => c.name !== 'w:name'))
  const left = elementsOf(root).flatMap((e) => (e.name === 'w:abstractNum' ? (kept.counters.has(e.attributes['w:abstractNumId'] ?? '') ? [levels(e, e.attributes['w:abstractNumId'] ?? '')] : []) : e.name === 'w:num' ? (kept.lists.has(e.attributes['w:numId'] ?? '') ? [levels(e, valueOf(e, 'w:abstractNumId') ?? '')] : []) : [e]))
  const find = (e: Element): void => { if (e.name === 'w:lvlPicBulletId') pictures.add(e.attributes['w:val'] ?? ''); for (const c of elementsOf(e)) find(c) }
  for (const e of left) find(e)
  return withChildren(root, left.filter((e) => e.name !== 'w:numPicBullet' || pictures.has(e.attributes['w:numPicBulletId'] ?? '')))
}

const kept: ReadonlySet<string> = new Set([
  'w:view', 'w:zoom', 'w:mirrorMargins', 'w:alignBordersAndEdges', 'w:bordersDoNotSurroundHeader', 'w:bordersDoNotSurroundFooter', 'w:gutterAtTop', 'w:stylePaneFormatFilter', 'w:defaultTabStop', 'w:autoHyphenation', 'w:consecutiveHyphenLimit', 'w:hyphenationZone',
  'w:doNotHyphenateCaps', 'w:evenAndOddHeaders', 'w:bookFoldRevPrinting', 'w:bookFoldPrinting', 'w:characterSpacingControl', 'w:noLineBreaksAfter', 'w:noLineBreaksBefore', 'w:footnotePr', 'w:endnotePr', 'w:compat', 'm:mathPr', 'w:themeFontLang', 'w:clrSchemeMapping', 'w:decimalSymbol', 'w:listSeparator', 'w:displayBackgroundShape',
])
export const shownSettings = (root: Element): Element => only(root, (e) => kept.has(e.name))
