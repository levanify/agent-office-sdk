import { child, type Element } from '@office/ooxml'
import type { ParagraphFormat } from '../model/paragraph-format.ts'
import { idOf, sameTree } from '../model/tree.ts'
import { floatPlace, type FloatPlace } from './float-place.ts'
import { keptBlock } from './kept-blocks.ts'
import type { LayoutWork } from './layout-work.ts'
import { sectionBreakIn, shownParagraph } from './shown-paragraph.ts'
import { placedDown, type Barrier, type BlockStrips, type Carry, type Dress, type Floats, type Stack, type Strip, type TextStrip } from './strips.ts'
import { tableStrips } from './table-strips.ts'

export interface Around { readonly previous: Element | undefined; readonly next: Element | undefined; readonly carry: Carry; readonly width: number }
const noFloats: Readonly<Floats> = { left: 0, right: 0, until: 0, barriers: [] }
export const freshStart: Readonly<Carry> = { after: 0, floats: noFloats }
const settingsOf = (e: Element | undefined, name: string): Element | undefined => child(child(e, 'w:pPr'), name)
const sameBox = (a: ParagraphFormat | undefined, b: ParagraphFormat, borders: boolean): boolean => a !== undefined && borders && a.left === b.left && a.right === b.right && a.fill === b.fill
const automatic = 14
function snapped(height: number, { line, lineRule, snaps }: ParagraphFormat, grid: number | undefined): number {
  if (grid === undefined || !snaps || lineRule === 'exact') return 0
  const times = lineRule === 'auto' ? line : 1, single = height / times
  return (Math.ceil(single / grid - 0.01) * grid - single) * times
}
function movedOn(f: Floats, by: number): Floats {
  const barriers = f.barriers.flatMap(({ from, to }) => (to <= by ? [] : [{ from: from - by, to: to - by }]))
  if (f.until <= by && barriers.length === 0) return noFloats
  return { left: f.until <= by ? 0 : f.left, right: f.until <= by ? 0 : f.right, until: Math.max(0, f.until - by), barriers }
}
const clearOf = (barriers: readonly Barrier[], at: number, height: number): number => barriers.reduce((y, { from, to }) => (y + height > from + 0.05 && y < to ? to : y), at)
const inOrder = (barriers: readonly Barrier[]): readonly Barrier[] => [...barriers].sort((a, b) => a.from - b.from)
const tallness = (strips: readonly Strip[]): number => strips.reduce((sum, s) => sum + s.before + s.height, 0)

function madeStrips(e: Element, { previous, next, carry, width }: Around, work: LayoutWork): BlockStrips {
  const { after, floats } = carry
  if (e.name === 'w:tbl') {
    const rows = tableStrips(e, width, work).map((row, n) => (n === 0 ? { ...row, before: clearOf(floats.barriers, after, row.height) } : row))
    return { strips: rows, carry: { after: 0, floats: movedOn(floats, tallness(rows)) } }
  }
  const formatOf = (x: Element | undefined): ParagraphFormat | undefined => (x?.name === 'w:p' ? work.doc.formatting.paragraph(x, work.inside) : undefined), styleOf = (x: Element | undefined): string | undefined => (x?.name === 'w:p' ? work.doc.formatting.styleOf(x) : undefined)
  const text = shownParagraph(e, work), { format, style } = text, above = formatOf(previous), below = formatOf(next), { borders } = format
  const own = format.contextual && styleOf(previous) === style && above !== undefined ? 0 : format.beforeAuto ? (previous === undefined ? 0 : automatic) : format.before
  const behind = above?.contextual === true && styleOf(previous) === style ? 0 : after
  const gap = previous === undefined || (format.pageBreakBefore && !work.cell) ? own : work.rules.gapsAdd ? own + behind : Math.max(own, behind)
  const opens = (format.pageBreakBefore && !work.cell) || !sameBox(above, format, sameTree(settingsOf(previous, 'w:pBdr'), settingsOf(e, 'w:pBdr')))
  const closes = (below?.pageBreakBefore === true && !work.cell) || !sameBox(below, format, sameTree(settingsOf(next, 'w:pBdr'), settingsOf(e, 'w:pBdr')))
  const dressed = format.fill !== undefined || Object.values(borders).some((l) => l !== undefined), dress: Dress | undefined = dressed ? { fill: format.fill, borders, from: format.left + Math.min(0, format.first), to: width - format.right } : undefined
  const upper = opens ? borders.top : borders.between, lead = upper === undefined ? 0 : upper.space + upper.width, tail = closes && borders.bottom !== undefined ? borders.bottom.space + borders.bottom.width : 0
  const across: FloatPlace[] = []
  let { left, right, until } = floats
  for (const f of text.floats) {
    const place = floatPlace(f, width)
    if (place === undefined) continue
    if (place.whole) across.push(place)
    else {
      until = Math.max(until, gap + place.bottom)
      if (place.side === 'left') left = Math.max(left, place.taken); else right = Math.max(right, place.taken)
    }
  }
  if (until <= gap + 0.5) { left = 0; right = 0; until = 0 }
  const laid = work.memory.cache.lay(text.paragraph, Math.max(6, width - left - right)), { lines } = laid, count = lines.length
  if (text.unseen && next !== undefined && !sectionBreakIn(e)) return { strips: [{ kind: 'text', block: idOf(e), text, laid, line: 0, left, height: 0, before: 0, lead: 0, room: 0, glued: true, dress: undefined, opens: false, closes: false, notes: [], starts: false, ends: undefined, floats: [] }], carry }
  const ends = text.breaks.map((b) => ({ kind: b.kind, line: Math.max(0, lines.findLastIndex((l) => l.from <= b.at)) }))
  const heights = lines.map((line, n) => line.height + snapped(line.height, format, work.grid) + (n === 0 ? lead : 0) + (n === count - 1 ? tail : 0)), room = across.sort((a, b) => a.top - b.top).reduce((sum, f) => (f.top < sum + (heights[0] ?? 0) - 0.05 ? Math.max(sum, f.bottom) : sum), 0)
  const barriers = inOrder([...floats.barriers, ...across.flatMap((f) => (f.bottom > room ? [{ from: gap + f.top, to: gap + f.bottom }] : []))])
  let bottom = 0
  const strips = lines.map((line, n): TextStrip => {
    const first = n === 0, last = n === count - 1, broken = ends.find((b) => b.line === n), above = first ? room : 0, height = (heights[n] ?? 0) + above, top = clearOf(barriers, first ? gap : bottom, height), before = top - bottom
    const glued = broken === undefined && !last && (format.keepLines || (format.widows && (n === 0 || n === count - 2))) || (last && format.keepNext && next !== undefined && broken === undefined && !sectionBreakIn(e))
    bottom = top + height
    return {
      kind: 'text', block: idOf(e), text, laid, line: n, left, height, before, room: above, lead: above + (first ? lead : 0) + snapped(line.height, format, work.grid) / 2, glued, dress, opens: first && opens, closes: last && closes,
      notes: text.notes.filter((x) => x.at >= line.from && (x.at < line.to || last)).map((x) => x.id), starts: first && format.pageBreakBefore, ends: broken?.kind, floats: first ? text.floats : [],
    }
  })
  return { strips, carry: { after: format.afterAuto ? automatic : format.after, floats: movedOn({ left, right, until, barriers }, tallness(strips)) } }
}
export const blockStrips = (e: Element, around: Around, work: LayoutWork): BlockStrips => keptBlock(e, around, work, () => madeStrips(e, around, work))
export const asTyped = (e: Element, { typed }: LayoutWork): Element => (typed !== undefined && typed.from === e ? typed.to : e)

export function stackOf(given: readonly Element[], width: number, work: LayoutWork): Stack {
  const strips: Strip[] = [], blocks = given.map((e) => asTyped(e, work))
  let carry = freshStart
  for (const [i, e] of blocks.entries()) {
    const made = blockStrips(e, { previous: blocks[i - 1], next: blocks[i + 1], carry, width }, work)
    strips.push(...made.strips)
    ;({ carry } = made)
  }
  let { after } = carry
  const last = strips.at(-1)
  if (work.cell && last?.kind === 'text' && last.line === 0 && last.laid.shaped.text === '' && last.floats.length === 0 && strips.at(-2)?.kind === 'row') { strips[strips.length - 1] = { ...last, height: 0, before: 0 }; after = 0 }
  return { strips, after, height: placedDown(strips).height + after }
}
