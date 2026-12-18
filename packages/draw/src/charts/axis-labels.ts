import type { RowLabels } from './chart-spec.ts'
import { keptNumber, type Categories } from './chart-scales.ts'
import type { Axis, NumberLook } from './chart-spec.ts'
import { formatAt, formatOf, shown } from './formats-of-values.ts'
import { reach, type ChartWords, type WordStyle, type Written } from './chart-words.ts'

export interface AxisLabel { readonly at: number; readonly written: Written }
export interface LabelBand { readonly labels: readonly AxisLabel[]; readonly turn: number; readonly depth: number; readonly outer: readonly { readonly from: number; readonly to: number; readonly written: Written }[]; readonly rowHeight: number }
export const noBand: Readonly<LabelBand> = { labels: [], turn: 0, depth: 0, outer: [], rowHeight: 0 }
const cut = (text: string, most: number): string => (text.length <= most ? text : `${text.slice(0, Math.max(1, most - 1))}…`)

export function numberBand(texts: readonly { readonly at: number; readonly text: string }[], horizontal: boolean, length: number, words: ChartWords, style: WordStyle): LabelBand {
  const turn = style.turned ?? 0, all = texts.map(({ at, text }) => ({ at, written: words.write(text, style) })), sizes = all.map((l) => reach(l.written, turn)), along = Math.max(0, ...sizes.map((s) => (horizontal ? s.width : s.height))), gap = all.length > 1 ? length / (all.length - 1) : length, every = turn === 0 || !horizontal ? Math.max(1, Math.ceil((horizontal ? along + 4 : along * 0.9) / Math.max(0.1, gap))) : 1
  return { labels: all.filter((_, i) => i % every === 0), turn, depth: Math.max(0, ...sizes.map((s) => (horizontal ? s.height : s.width))), outer: [], rowHeight: 0 }
}
interface Wanted { readonly axis: Axis; readonly categories: Categories; readonly labels: RowLabels | undefined; readonly format: NumberLook | undefined; readonly from1904: boolean; readonly horizontal: boolean; readonly length: number; readonly deepest: number }
const measured = 60
function widest(texts: readonly string[], style: WordStyle, words: ChartWords): number {
  const some = texts.length <= measured ? texts : [...new Set(texts)].sort((a, b) => b.length - a.length).slice(0, measured)
  return some.reduce((most, t) => (t === '' ? most : Math.max(most, words.write(t, style).width)), 0)
}

export function categoryBand(w: Wanted, words: ChartWords, style: WordStyle): LabelBand {
  const { axis, categories, labels, horizontal, length, deepest } = w, inner = labels?.levels[0], skip = keptNumber(axis, 'c:tickLblSkip'), ticks = categories.ticks, dated = axis.kind === 'dates' && ticks.some((t) => t.serial !== undefined)
  const codeAt = (row: number): string => formatOf(w.format, labels === undefined ? undefined : formatAt(labels, row))
  const text = (t: Categories['ticks'][number]): string => (dated ? shown(t.serial ?? null, codeAt(t.row), w.from1904) : inner === undefined ? String(t.row + 1) : typeof inner[t.row] === 'number' ? shown(inner[t.row] ?? null, codeAt(t.row), w.from1904) : String(inner[t.row] ?? ''))
  const line = words.write('Ag', style).height, step = length / Math.max(1, ticks.length), fits = Math.max(1, Math.ceil((line * 0.95) / Math.max(0.01, step)))
  const outer = labels?.kind === 'levels' && axis.kept.find((e) => e.name === 'c:noMultiLvlLbl')?.attributes['val'] !== '1' ? outerRows(labels, categories, words, style, length) : { rows: [], height: 0 }
  if (!horizontal) {
    const every = skip ?? fits, turn = style.turned ?? 0, list = ticks.filter((_, i) => i % every === 0).map((t) => ({ at: t.at, written: words.write(cut(text(t), 80), style, turn === 0 ? deepest : undefined, 'right') }))
    return { labels: list, turn, depth: Math.max(0, ...list.map((l) => reach(l.written, turn).width)) + outer.height, outer: outer.rows, rowHeight: outer.rows.length === 0 ? 0 : line }
  }
  const asked = style.turned, texts = ticks.map(text), long = widest(texts.flatMap((t) => t.split(/\s+/)), style, words), one = widest(texts, style, words), numeric = dated || inner?.every((v) => v === null || typeof v === 'number') === true
  const flat = (every: number): LabelBand => { const list = ticks.filter((_, i) => i % every === 0).map((t) => ({ at: t.at, written: words.write(text(t), style, Math.max(8, step * every - 4)) })); return { labels: list, turn: 0, depth: Math.max(0, ...list.map((l) => l.written.height)) + outer.height, outer: outer.rows, rowHeight: outer.rows.length === 0 ? 0 : line } }
  if (asked === 0 || (asked === undefined && (one <= step * (skip ?? 1) - 3 || (long <= step * (skip ?? 1) - 3 && flat(skip ?? 1).depth <= Math.min(deepest, line * 3.2))))) return flat(skip ?? (asked === 0 ? Math.max(1, Math.ceil((long + 3) / Math.max(1, step))) : 1))
  if (asked === undefined && numeric) return flat(skip ?? Math.max(1, Math.ceil((one + 6) / Math.max(1, step))))
  const turn = asked ?? (step >= line * 1.2 || one > deepest ? -45 : -90), every = skip ?? fits, share = Math.abs(turn) === 90 ? 1 : 0.72
  const list = ticks.filter((_, i) => i % every === 0).map((t) => ({ at: t.at, written: shortened(text(t), deepest / share, words, style) }))
  return { labels: list, turn, depth: Math.max(0, ...list.map((l) => reach(l.written, turn).height)) + outer.height, outer: outer.rows, rowHeight: outer.rows.length === 0 ? 0 : line }
}
function shortened(text: string, most: number, words: ChartWords, style: WordStyle): Written {
  const whole = words.write(text, style)
  if (whole.width <= most) return whole
  return words.write(cut(text, Math.max(3, Math.floor(text.length * most / whole.width))), style)
}
function outerRows(labels: RowLabels, categories: Categories, words: ChartWords, style: WordStyle, length: number): { readonly rows: LabelBand['outer']; readonly height: number } {
  const rows: LabelBand['outer'][number][] = [], level = labels.levels[1] ?? [], line = words.write('Ag', style).height
  for (let i = 0; i < categories.count;) {
    let next = i + 1
    while (next < categories.count && (level[next] ?? '') === '') next++
    const from = categories.edge(i), to = categories.edge(next), text = String(level[i] ?? '')
    rows.push({ from, to, written: shortened(text, Math.abs(to - from) * length - 4, words, style) })
    i = next
  }
  return { rows, height: line + 4 }
}
