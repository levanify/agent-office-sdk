import { readFile } from 'node:fs/promises'
import { refuse, type Refusal } from '@office/core'
import { loadFonts, type Cut, type Pages } from '@office/draw'
import { mediaIn, type Drawn } from './drawn-pictures.ts'
import type { DrawnForChat } from './page-for-chat.ts'
import { pagesToPdf } from './pages-to-pdf.ts'

interface PicturePainter {
  readonly cut?: (bytes: Uint8Array, cut: Cut) => Promise<Uint8Array | undefined>
  readonly picture: (pages: Pages, index: number) => Promise<Drawn | Refusal>
  readonly pdf: (pages: Pages, title: string) => Promise<Drawn | Refusal>
  readonly forChat: (pages: Pages) => Promise<DrawnForChat | Refusal>
}
const sharpness = 2
function withoutCanvas(error: unknown): undefined {
  if (error instanceof Error && error.message.includes('native binding')) return undefined
  throw error
}
const noPictures = (): Refusal => refuse('unsupported', 'This server cannot draw pictures, because the part of @napi-rs/canvas for its kind of computer is not installed. Whoever runs the server can install it')
function hasPictures(pages: Pages): boolean {
  for (let i = 0; i < pages.count; i++) if (mediaIn(pages.page(i)?.instructions ?? []).size > 0) return true
  return false
}

export async function picturePainter(fontFolder: URL): Promise<PicturePainter> {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))), drawing = await import('./page-to-png.ts').catch(withoutCanvas), cutting = drawing === undefined ? undefined : await import('./cut-picture.ts'), chat = drawing === undefined ? undefined : await import('./page-for-chat.ts')
  return {
    ...(drawing === undefined || cutting === undefined ? {} : { cut: (bytes: Uint8Array, cut: Cut) => cutting.cutPicture(bytes, cut, fonts) }),
    picture: async (pages, index) => {
      if (drawing === undefined) return noPictures()
      const made = await drawing.pageToPng(pages, index, sharpness, fonts)
      return made ?? refuse('invalid', pages.count === 0 ? 'There is nothing to draw here' : `There is no page ${index + 1}. The last one is ${pages.count}`)
    },
    forChat: async (pages) => await chat?.pageForChat(pages, fonts) ?? noPictures(),
    pdf: async (pages, title) => {
      if (pages.count === 0) return refuse('invalid', 'There is nothing to print here')
      return drawing === undefined && hasPictures(pages) ? noPictures() : pagesToPdf(pages, fonts, { title, made: new Date() })
    },
  }
}
