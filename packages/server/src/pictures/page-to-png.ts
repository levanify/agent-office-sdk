import { Effect } from 'effect'
import * as canvas from '@napi-rs/canvas'
import { isRefusal } from '@office/core'
import { mostDots, pagePicture, type FontBook, type Pages } from '@office/draw'
import { drawing, type Drawn } from './drawn-pictures.ts'

export const pixelBudget = mostDots
export const pageToPng = (
  pages: Pages,
  index: number,
  scale: number,
  fonts: FontBook,
): Effect.Effect<Drawn | undefined> => pageImage(pages, index, scale, fonts, 'png')
export const pageImage = Effect.fn('pageImage')(function* (
  pages: Pages,
  index: number,
  scale: number,
  fonts: FontBook,
  format: 'png' | 'jpeg',
) {
  const made = yield* drawing(() => pagePicture(pages, index, { canvas, fonts, TextDecoder, scale, format }))
  return isRefusal(made) ? undefined : made
})
