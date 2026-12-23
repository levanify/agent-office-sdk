import type { ParagraphCache } from '@office/draw'
import { at, type Element } from '@office/ooxml'
import type { Palette } from '../model/colour.ts'
import type { DeckReader } from '../model/deck.ts'
import type { Surroundings } from '../model/inherit.ts'
import type { TextAround, ThemeFonts } from './paragraphs.ts'
import type { Painting } from './paint-fill.ts'
import type { KnownShape } from './placed-shape.ts'

export interface PageWork {
  readonly deck: DeckReader
  readonly around: Surroundings
  readonly palette: Palette
  readonly fonts: ThemeFonts
  readonly cache: ParagraphCache
  readonly slideNumber: number
  readonly note: (text: string) => void
  readonly known?: KnownShape | undefined
}
export const themeFonts = (theme: Element | undefined): ThemeFonts => {
  const face = (kind: string): string | undefined => {
    const name = at(theme, 'a:themeElements', 'a:fontScheme', kind, 'a:latin')?.attributes['typeface']
    return name === '' ? undefined : name
  }
  return { heading: face('a:majorFont') ?? 'Calibri Light', body: face('a:minorFont') ?? 'Calibri' }
}
export const paintingFor = ({ deck, cache, note }: PageWork, of: string): Painting => ({ deck, cache, note, of })
export const textAroundFor = (
  { deck, palette, fonts, slideNumber, note }: Pick<PageWork, 'deck' | 'palette' | 'fonts' | 'slideNumber' | 'note'>,
  of: string,
): TextAround => ({
  palette,
  fonts,
  slideNumber,
  note,
  of,
  numberOf: (path) => {
    const index = deck.slides.findIndex((s) => s.path === path)
    return index < 0 ? undefined : index + 1
  },
})
