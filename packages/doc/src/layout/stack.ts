import { child, type Element } from '@office/ooxml'
import type { ParagraphFormat } from '../model/paragraph-format.ts'
import { idOf } from '../model/tree.ts'
import { sameTree } from '../model/tree.ts'
import type { LayoutWork } from './layout-work.ts'
import { floatPlace } from './float-place.ts'
import { sectionBreakIn, shownParagraph, type ShownParagraph } from './shown-paragraph.ts'
import { placedDown, type Dress, type Stack, type Strip, type TextStrip } from './strips.ts'
import { tableStrips } from './table-strips.ts'

interface Beside { readonly left: number; readonly right: number; readonly until: number }
const settingsOf = (e: Element | undefined, name: string): Element | undefined => child(child(e, 'w:pPr'), name)
const sameBox = (a: ParagraphFormat | undefined, b: ParagraphFormat, borders: boolean): boolean => a !== undefined && borders && a.left === b.left && a.right === b.right && a.fill === b.fill
const automatic = 14
function snapped(height: number, { line, lineRule, snaps }: ParagraphFormat, grid: number | undefined): number {
  if (grid === undefined || !snaps || lineRule === 'exact') return 0
  const times = lineRule === 'auto' ? line : 1, single = height / times
  return (Math.ceil(single / grid - 0.01) * grid - single) * times
}

export function stackOf(blocks: readonly Element[], width: number, work: LayoutWork): Stack {
  const strips: Strip[] = [], shown = new Map<Element, ShownParagraph>()
  const formatOf = (e: Element | undefined): ParagraphFormat | undefined => (e?.name === 'w:p' ? work.doc.formatting.paragraph(e, work.inside) : undefined)
  const styleOf = (e: Element | undefined): string | undefined => (e?.name === 'w:p' ? work.doc.formatting.styleOf(e) : undefined)
  let after = 0, y = 0
  let barrier = { from: 0, until: 0 }
  let beside: Beside = { left: 0, right: 0, until: 0 }
  const put = (strip: Strip): void => { strips.push(strip); y += strip.before + strip.height }
  for (const [i, e] of blocks.entries()) {
    const previous = blocks[i - 1], next = blocks[i + 1]
    if (e.name === 'w:tbl') {
      tableStrips(e, width, work).forEach((row, n) => put(n === 0 ? { ...row, before: after } : row))
      after = 0
      continue
    }
    const text = shownParagraph(e, work), { format, style } = text, above = formatOf(previous), below = formatOf(next), tight = format.contextual
    shown.set(e, text)
    const own = tight && styleOf(previous) === style && above !== undefined ? 0 : format.beforeAuto ? (i === 0 ? 0 : automatic) : format.before
    const behind = above?.contextual === true && styleOf(previous) === style ? 0 : after, gap = previous === undefined ? own : work.rules.gapsAdd ? own + behind : Math.max(own, behind)
    after = format.afterAuto ? automatic : format.after
    const opens = !(sameBox(above, format, sameTree(settingsOf(previous, 'w:pBdr'), settingsOf(e, 'w:pBdr')))), closes = !(sameBox(below, format, sameTree(settingsOf(next, 'w:pBdr'), settingsOf(e, 'w:pBdr')))), { borders } = format
    const dressed = format.fill !== undefined || Object.values(borders).some((l) => l !== undefined), dress: Dress | undefined = dressed ? { fill: format.fill, borders, from: format.left + Math.min(0, format.first), to: width - format.right } : undefined
    const upper = opens ? borders.top : borders.between, lead = upper === undefined ? 0 : upper.space + upper.width, tail = closes && borders.bottom !== undefined ? borders.bottom.space + borders.bottom.width : 0
    let push = 0, under = barrier
    for (const f of text.floats) {
      const place = floatPlace(f, width)
      if (place === undefined) continue
      if (place.whole) { if (place.top < 8) push = Math.max(push, place.bottom); else under = { from: y + gap + place.top, until: y + gap + place.bottom } }
      else beside = { ...beside, until: Math.max(beside.until, y + gap + place.bottom), [place.side]: Math.max(beside[place.side], place.taken) }
    }
    if (beside.until <= y + gap + 0.5) beside = { left: 0, right: 0, until: 0 }
    const narrow = beside.left + beside.right, laid = work.memory.cache.lay(text.paragraph, Math.max(6, width - narrow)), { lines } = laid, count = lines.length
    if (barrier.until > y + gap && barrier.from < y + gap + push + laid.height) push = Math.max(push, barrier.until - y - gap)
    const ends = text.breaks.map((b) => ({ kind: b.kind, line: Math.max(0, lines.findLastIndex((l) => l.from <= b.at)) }))
    barrier = under
    lines.forEach((line, n): void => {
      const first = n === 0, last = n === count - 1, broken = ends.find((b) => b.line === n)
      const extra = snapped(line.height, format, work.grid)
      const glued = broken === undefined && !last && (format.keepLines || (format.widows && (n === 0 || n === count - 2))) || (last && format.keepNext && next !== undefined && broken === undefined && !sectionBreakIn(e))
      put({
        kind: 'text', block: idOf(e), text, laid, line: n, left: beside.left, height: line.height + extra + (first ? lead : 0) + (last ? tail : 0), before: first ? gap + push : 0, lead: (first ? lead : 0) + extra / 2, glued, dress, opens: first && opens, closes: last && closes,
        notes: text.notes.filter((x) => x.at >= line.from && (x.at < line.to || last)).map((x) => x.id), starts: first && format.pageBreakBefore, ends: broken?.kind, floats: first ? text.floats : [],
      } satisfies TextStrip)
    })
  }
  const last = strips.at(-1)
  if (work.cell && last?.kind === 'text' && last.line === 0 && last.laid.shaped.text === '' && last.floats.length === 0 && strips.at(-2)?.kind === 'row') { strips[strips.length - 1] = { ...last, height: 0, before: 0 }; after = 0 }
  return { strips, after, height: placedDown(strips).height + after }
}
