import { createCanvas, Path2D } from '@napi-rs/canvas'
import { PagePainter, type FontBook, type Pages } from '@office/draw'
import { mediaIn, readyPictures, pictureNotes, type Bitmap, type Drawn } from './drawn-pictures.ts'

const most = 60_000_000
export async function pageToPng(pages: Pages, index: number, scale: number, fonts: FontBook): Promise<Drawn | undefined> {
  const page = pages.page(index)
  if (page === undefined) return undefined
  const names = mediaIn(page.instructions), pictures = await readyPictures(pages, names, fonts), fits = Math.min(scale, Math.sqrt(most / Math.max(1, page.width * page.height)))
  const canvas = createCanvas(Math.max(1, Math.round(page.width * fits)), Math.max(1, Math.round(page.height * fits)))
  new PagePainter<Path2D, Bitmap>({ path: (path) => new Path2D(path), picture: (name) => pictures.get(name) }, fonts).page(canvas.getContext('2d'), page, fits)
  return { bytes: await canvas.encode('png'), notExact: [...page.notExact, ...pictureNotes(names, pictures)] }
}
