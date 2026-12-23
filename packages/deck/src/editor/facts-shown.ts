import type { Element } from '@office/ooxml'
import { chartFacts, type ChartFacts } from '@office/draw/editor'
import { toPoints } from '../model/ids.ts'
import { shapesRead } from '../model/reading-order.ts'
import type { ShapeView } from '../model/shapes.ts'
import { wordsOf } from '../read/shape-words.ts'
import { gridOf, rowsOf } from '../model/table-cells.ts'
import { tableIn } from '../model/table-ids.ts'
import type { CellBox } from './chosen-cells.ts'
import { cellBox } from './command-edits.ts'
import type { DeckView } from './deck-view.ts'
import {
  layoutNames,
  shapeFacts,
  slideFacts,
  themeColoursOf,
  type ShapeFacts,
  type SlideFacts,
  type ThemeColour,
} from './shape-facts.ts'

export interface CellFacts extends CellBox {
  readonly wide: number
  readonly high: number
}
function cellFacts(view: DeckView): CellFacts | undefined {
  const [id] = view.choice.shapes,
    box = cellBox(view),
    table = id === undefined ? undefined : tableIn(view.elementOf(id)),
    size = (of: Element | undefined, name: string): number => toPoints(Number(of?.attributes[name] ?? 0))
  return table === undefined || box === undefined
    ? undefined
    : { ...box, wide: size(gridOf(table)[box.fromColumn], 'w'), high: size(rowsOf(table)[box.fromRow], 'h') }
}
export interface SaidShape {
  readonly id: string
  readonly says: string
}
export interface Facts {
  readonly shape: ShapeFacts | undefined
  readonly slide: SlideFacts | undefined
  readonly chart: ChartFacts | undefined
  readonly theme: readonly ThemeColour[]
  readonly cells: CellFacts | undefined
  readonly layouts: readonly string[]
  readonly words: readonly SaidShape[]
}
const saidOf = ({ name, description }: ShapeView, words: string): string =>
  `${name}: ${description === '' || words === description ? '' : `${description}. `}${words}`
export class FactsShown {
  readonly #view: DeckView
  #known: { readonly version: number; readonly choice: object; readonly facts: Facts } | undefined
  constructor(view: DeckView) {
    this.#view = view
  }
  get now(): Facts {
    const { deck, entry, choice, chosen, shown } = this.#view,
      { version } = shown,
      known = this.#known
    if (known?.version === version && known.choice === choice) return known.facts
    const [only] = chosen,
      one = chosen.length >= 1 ? only : undefined
    const made: Facts =
      entry === undefined
        ? {
            shape: undefined,
            slide: undefined,
            chart: undefined,
            theme: [],
            cells: undefined,
            layouts: layoutNames(deck, undefined),
            words: [],
          }
        : {
            shape: one === undefined ? undefined : shapeFacts(deck, entry, one.id),
            slide: slideFacts(deck, entry),
            chart: one?.kind === 'chart' && chosen.length === 1 ? chartFacts(deck, `${entry.id}/${one.id}`) : undefined,
            theme: themeColoursOf(deck, entry),
            cells: cellFacts(this.#view),
            layouts: layoutNames(deck, entry),
            words: shapesRead(shown.deck.tree(entry.path)).map((s) => ({
              id: s.id,
              says: saidOf(s, wordsOf(shown.deck, entry, s)),
            })),
          }
    const same = <T>(before: T | undefined, after: T): T =>
        before !== undefined && JSON.stringify(before) === JSON.stringify(after) ? before : after,
      facts: Facts = {
        shape: same(known?.facts.shape, made.shape),
        slide: same(known?.facts.slide, made.slide),
        chart: same(known?.facts.chart, made.chart),
        theme: same(known?.facts.theme, made.theme),
        cells: same(known?.facts.cells, made.cells),
        layouts: same(known?.facts.layouts, made.layouts),
        words: same(known?.facts.words, made.words),
      }
    this.#known = { version, choice, facts }
    return facts
  }
}
