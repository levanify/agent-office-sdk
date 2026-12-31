import * as canvas from '@napi-rs/canvas'
import { isRefusal } from '@office/core'
import { mostDots, pagePicture, type FontBook, type Pages } from '@office/draw'
import type { Drawn } from './drawn-pictures.ts'

export const pixelBudget = mostDots
export const pageToPng = (pages: Pages, index: number, scale: number, fonts: FontBook): Promise<Drawn | undefined> =>
  pageImage(pages, index, scale, fonts, 'png')
export async function pageImage(
  pages: Pages,
  index: number,
  scale: number,
  fonts: FontBook,
  format: 'png' | 'jpeg',
): Promise<Drawn | undefined> {
  const made = await pagePicture(pages, index, { canvas, fonts, TextDecoder, scale, format })
  return isRefusal(made) ? undefined : made
}
