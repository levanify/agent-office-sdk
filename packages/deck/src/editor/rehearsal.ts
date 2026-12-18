import type { Context, RawEdit } from '@office/core'
import { Margin } from '@office/draw'
import type { Element } from '@office/ooxml'
import { cropPicture } from '../edits/pictures/crop-picture.ts'
import { setPosition } from '../edits/shapes/set-position.ts'
import { setTableLayout } from '../edits/tables/set-table-layout.ts'
import { setTextStyle } from '../edits/text/set-text-style.ts'
import { setText } from '../edits/text/set-text.ts'
import { Deck, type DeckReader } from '../model/deck.ts'
import { treePart, type Part } from '../model/parts.ts'
import { kindOfRelation } from '../model/relations.ts'
import type { SlideEntry } from '../model/slides.ts'

const steps: ReadonlyMap<string, Pick<typeof setText, 'prepare'>> = new Map<string, Pick<typeof setText, 'prepare'>>([['setPosition', setPosition], ['setTableLayout', setTableLayout], ['cropPicture', cropPicture], ['setText', setText], ['setTextStyle', setTextStyle]])
const quiet: Readonly<Context> = { ids: { next: () => 'rehearsal' }, author: '', now: '2026-01-01T00:00:00.000Z', linked: () => undefined, upload: () => undefined }
const drawnFrom: ReadonlySet<string> = new Set(['slideLayout', 'slideMaster', 'theme', 'chart', 'diagramDrawing', 'diagramData', 'tableStyles'])

export class Rehearsal {
  readonly #deck: Deck
  readonly #entry: SlideEntry
  readonly #tree: Element | undefined
  constructor(deck: DeckReader, entry: SlideEntry) {
    const parts = new Map<string, Part>(deck.paths.flatMap((path) => { const part = deck.part(path); return part === undefined ? [] : [[path, part] as const] })), seen = new Set<string>()
    const open = (path: string): void => {
      const part = parts.get(path), tree = part === undefined || seen.has(path) ? undefined : deck.tree(path)
      seen.add(path)
      if (part === undefined || tree === undefined) return
      parts.set(path, treePart(part.type, tree, part.relations))
      for (const r of part.relations) if (!r.external && drawnFrom.has(kindOfRelation(r.type)) && r.type.length > 0) open(r.target)
    }
    open(deck.main)
    open(entry.path)
    this.#entry = entry
    this.#tree = deck.tree(entry.path)
    this.#deck = new Deck({ title: deck.title, savedTitle: deck.savedTitle, main: deck.main, slides: deck.slides, sections: deck.sections, parts, margin: new Margin() })
  }
  readonly after = (edits: readonly RawEdit[]): DeckReader | string => {
    if (this.#tree !== undefined) this.#deck.putTree(this.#entry.path, this.#tree)
    for (const { edit, ...input } of edits) {
      const prepared = steps.get(edit)?.prepare(this.#deck, input, quiet)
      if (prepared === undefined) continue
      if ('refused' in prepared) return prepared.message
      const done = prepared.run(this.#deck)
      if ('refused' in done) return done.message
    }
    return this.#deck
  }
}
