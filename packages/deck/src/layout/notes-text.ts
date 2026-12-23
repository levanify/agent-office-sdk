import { layoutText, rectangle, type Instruction, type ParagraphCache, type TextLayout } from '@office/draw'
import { child } from '@office/ooxml'
import { paletteOf } from '../model/colour.ts'
import type { DeckReader } from '../model/deck.ts'
import { surroundings } from '../model/inherit.ts'
import { notesShape } from '../model/note-paragraphs.ts'
import { masterPath } from '../model/print-master.ts'
import { slideBackground } from '../model/slide-background.ts'
import { firstSlideNumber } from '../model/slide-numbers.ts'
import type { SlideEntry } from '../model/slides.ts'
import { styleLayers } from '../model/text-layers.ts'
import { textAroundFor, themeFonts } from './page-work.ts'
import { filled } from './paint-fill.ts'
import { paragraphsFor } from './paragraphs.ts'

export interface NotesText {
  readonly text: TextLayout
  readonly ink: string
  readonly background: readonly Instruction[]
  readonly notExact: readonly string[]
}
interface Paper {
  readonly width: number
  readonly height: number
  readonly margin: number
}
export const usualInk = '#202933'
export function notesText(
  deck: DeckReader,
  entry: SlideEntry,
  { width, height, margin }: Paper,
  cache: ParagraphCache,
): NotesText {
  const path = deck.related(entry.path, 'notesSlide') ?? masterPath(deck, 'notes'),
    around = path === undefined ? undefined : surroundings(deck, path),
    notes = new Set<string>(),
    note = (text: string): void => {
      notes.add(text)
    },
    frame = { x: margin, y: 0, width: width - 2 * margin, height }
  const lay = (paragraphs: ReturnType<typeof paragraphsFor>): TextLayout =>
    layoutText(paragraphs, { frame, wrap: true, anchor: 'top' }, cache)
  if (around === undefined) return { text: lay([]), ink: usualInk, background: [], notExact: [] }
  const palette = paletteOf(around),
    shape = around.slide.name === 'p:notes' ? notesShape(around.slide) : undefined,
    body = child(shape, 'p:txBody'),
    slideNumber = (deck.numberOf(entry.id) ?? 1) - 1 + firstSlideNumber(deck)
  const text = textAroundFor({ deck, palette, fonts: themeFonts(around.theme), slideNumber, note }, ''),
    laid = lay(body === undefined ? [] : paragraphsFor(body, styleLayers(around, shape), text)),
    paper = rectangle(0, 0, width, height)
  return {
    text: laid,
    ink: palette.colours.get('tx1') ?? usualInk,
    background: filled(paper, { x: 0, y: 0, width, height }, slideBackground(around, palette).fill, 0, {
      deck,
      cache,
      note,
      of: '',
    }),
    notExact: [...laid.notExact, ...notes],
  }
}
