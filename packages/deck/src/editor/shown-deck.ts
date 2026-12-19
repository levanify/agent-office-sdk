import type { ParagraphCache } from '@office/draw'
import { applyChanges } from '../model/changes.ts'
import type { DeckReader } from '../model/deck.ts'
import { lostChanges } from '../model/lost-numbers.ts'
import type { SlideEntry } from '../model/slides.ts'
import type { DeckView } from './deck-view.ts'
import { PageDrawings, type SlidePage } from './page-drawings.ts'

interface Shown { readonly version: number; readonly lost: string; readonly deck: DeckReader; readonly slides: ReadonlySet<string> }
export class ShownDeck {
  readonly #view: DeckView
  readonly #pages: PageDrawings
  #shown: Shown | undefined
  #turn = 0
  constructor(view: DeckView, cache: ParagraphCache) { this.#view = view; this.#pages = new PageDrawings(cache) }
  get deck(): DeckReader { return this.#now().deck }
  get version(): number { const { version } = this.#now(); return version + this.#turn }
  readonly forget = (): void => { this.#pages.forget() }
  readonly page = (entry: SlideEntry): SlidePage | undefined => { const { deck, slides } = this.#now(); return (slides.has(entry.id) ? this.#pages : this.#view.pages).page(deck, entry) }
  readonly isReady = (entry: SlideEntry): boolean => { const { deck, slides } = this.#now(); return (slides.has(entry.id) ? this.#pages : this.#view.pages).isReady(deck, entry) }
  #now(): Shown {
    const { links, host } = this.#view, { version, reader } = host.view(), gone = links.all.filter((l) => l.state === 'gone'), lost = gone.map((l) => l.id).join(' '), known = this.#shown
    if (known?.version === version && known.lost === lost) return known
    if (known !== undefined && known.lost !== lost) this.#turn++
    return this.#shown = { version, lost, deck: gone.length === 0 ? reader : withoutLost(reader, new Set(gone.map((l) => l.id))), slides: new Set(gone.map((l) => l.at.split('/')[0] ?? '')) }
  }
}
function withoutLost(deck: DeckReader, lost: ReadonlySet<string>): DeckReader {
  const copy = deck.copied(), all = lostChanges(deck, lost)
  if (all !== undefined) applyChanges(copy, all)
  return copy
}
