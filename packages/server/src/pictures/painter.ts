import { readFile } from 'node:fs/promises'
import { refuse, type Refusal } from '@office/core'
import { loadFonts, type Pages } from '@office/draw'
import type { Drawn } from './drawn-pictures.ts'
import { pagesToPdf } from './pages-to-pdf.ts'
import { pageToPng } from './page-to-png.ts'

interface PicturePainter {
  readonly picture: (pages: Pages, index: number) => Promise<Drawn | Refusal>
  readonly pdf: (pages: Pages, title: string) => Promise<Drawn | Refusal>
}
const sharpness = 2

export async function picturePainter(fontFolder: URL): Promise<PicturePainter> {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  return {
    picture: async (pages, index) => {
      const made = await pageToPng(pages, index, sharpness, fonts)
      return made ?? refuse('invalid', pages.count === 0 ? 'There is nothing to draw here' : `There is no page ${index + 1}. The last one is ${pages.count}`)
    },
    pdf: async (pages, title) => (pages.count === 0 ? refuse('invalid', 'There is nothing to print here') : pagesToPdf(pages, fonts, { title, made: new Date() })),
  }
}
