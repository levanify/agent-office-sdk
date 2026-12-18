import type { Element } from '@office/ooxml'
import { toPoints } from '../model/ids.ts'
import { gridOf, rowsOf } from '../model/table-cells.ts'
import { tableIn } from '../model/table-ids.ts'
import type { CellBox } from './chosen-cells.ts'
import { cellBox } from './command-edits.ts'
import { chartFacts, type ChartFacts } from './chart-facts.ts'
import type { DeckView } from './deck-view.ts'
import { shapeFacts, slideFacts, themeColoursOf, type ShapeFacts, type SlideFacts, type ThemeColour } from './shape-facts.ts'

export interface CellFacts extends CellBox { readonly wide: number; readonly high: number }
function cellFacts(view: DeckView): CellFacts | undefined {
  const [id] = view.choice.shapes, box = cellBox(view), table = id === undefined ? undefined : tableIn(view.elementOf(id)), size = (of: Element | undefined, name: string): number => toPoints(Number(of?.attributes[name] ?? 0))
  return table === undefined || box === undefined ? undefined : { ...box, wide: size(gridOf(table)[box.fromColumn], 'w'), high: size(rowsOf(table)[box.fromRow], 'h') }
}
export interface Facts { readonly shape: ShapeFacts | undefined; readonly slide: SlideFacts | undefined; readonly chart: ChartFacts | undefined; readonly theme: readonly ThemeColour[]; readonly cells: CellFacts | undefined }
export class FactsShown {
  readonly #view: DeckView
  #known: { readonly version: number; readonly choice: object; readonly facts: Facts } | undefined
  constructor(view: DeckView) { this.#view = view }
  get now(): Facts {
    const { deck, entry, choice, host, chosen } = this.#view, { version } = host.view(), known = this.#known
    if (known?.version === version && known.choice === choice) return known.facts
    const [only] = chosen, one = chosen.length >= 1 ? only : undefined
    const made: Facts = entry === undefined ? { shape: undefined, slide: undefined, chart: undefined, theme: [], cells: undefined } : { shape: one === undefined ? undefined : shapeFacts(deck, entry, one.id), slide: slideFacts(deck, entry), chart: one?.kind === 'chart' && chosen.length === 1 ? chartFacts(deck, `${entry.id}/${one.id}`) : undefined, theme: themeColoursOf(deck, entry), cells: cellFacts(this.#view) }
    const same = <T,>(before: T | undefined, after: T): T => (before !== undefined && JSON.stringify(before) === JSON.stringify(after) ? before : after), facts: Facts = { shape: same(known?.facts.shape, made.shape), slide: same(known?.facts.slide, made.slide), chart: same(known?.facts.chart, made.chart), theme: same(known?.facts.theme, made.theme), cells: same(known?.facts.cells, made.cells) }
    const whole = known !== undefined && known.facts.shape === facts.shape && known.facts.slide === facts.slide && known.facts.chart === facts.chart && known.facts.theme === facts.theme && known.facts.cells === facts.cells ? known.facts : facts
    this.#known = { version, choice, facts: whole }
    return whole
  }
}
