import { Effect } from 'effect'
import { readFile } from 'node:fs/promises'
import { refuse, type Refusal } from '@office/core'
import { loadFonts, type FontBook, type Cut, type Pages } from '@office/draw'
import { mediaIn, type Drawn } from './drawn-pictures.ts'
import type { DrawnForChat } from './page-for-chat.ts'
import { pagesToPdf } from './pages-to-pdf.ts'

interface PicturePainter {
  readonly fonts: FontBook
  readonly still: (
    pages: Pages,
    index: number,
    image: { readonly format: 'png' | 'jpeg'; readonly width: number | undefined },
  ) => Effect.Effect<Drawn | Refusal>
  readonly cut?: (bytes: Uint8Array, cut: Cut) => Effect.Effect<Uint8Array | undefined>
  readonly picture: (pages: Pages, index: number) => Effect.Effect<Drawn | Refusal>
  readonly pdf: (pages: Pages, title: string, made?: Date) => Effect.Effect<Drawn | Refusal>
  readonly forChat: (pages: Pages) => Effect.Effect<DrawnForChat | Refusal>
}
const sharpness = 2
const lacksCanvas = (error: unknown): boolean => error instanceof Error && error.message.includes('native binding')
const noPictures = (): Refusal =>
  refuse(
    'unsupported',
    'This server cannot draw pictures, because the part of @napi-rs/canvas for its kind of computer is not installed. Whoever runs the server can install it',
  )
function hasPictures(pages: Pages): boolean {
  for (let i = 0; i < pages.count; i++) if (mediaIn(pages.page(i)?.instructions ?? []).size > 0) return true
  return false
}

export const picturePainter = Effect.fn('picturePainter')(function* (
  fontFolder: URL,
): Effect.fn.Return<PicturePainter> {
  const fonts = yield* Effect.promise(() => loadFonts((file) => readFile(new URL(file, fontFolder)))),
    drawing = yield* Effect.tryPromise({ try: () => import('./page-to-png.ts'), catch: (error) => error }).pipe(
      Effect.catchIf(lacksCanvas, () => Effect.undefined),
      Effect.orDie,
    ),
    cutting = drawing === undefined ? undefined : yield* Effect.promise(() => import('./cut-picture.ts')),
    chat = drawing === undefined ? undefined : yield* Effect.promise(() => import('./page-for-chat.ts'))
  return {
    fonts,
    ...(drawing === undefined || cutting === undefined
      ? {}
      : { cut: (bytes: Uint8Array, cut: Cut) => cutting.cutPicture(bytes, cut, fonts) }),
    still: (pages, index, { format, width }) =>
      Effect.gen(function* () {
        if (drawing === undefined) return noPictures()
        const page = pages.page(index)
        if (page === undefined) return refuse('invalid', 'Choose a page to export')
        const scale = width === undefined ? sharpness : width / page.width
        if (
          !Number.isFinite(scale) ||
          scale <= 0 ||
          page.height * scale > 16000 ||
          page.width * page.height * scale * scale > drawing.pixelBudget
        )
          return refuse('invalid', 'Choose a smaller picture or a smaller part of this page')
        const made = yield* drawing.pageImage(pages, index, scale, fonts, format)
        return made ?? noPictures()
      }),
    picture: (pages, index) =>
      Effect.gen(function* () {
        if (drawing === undefined) return noPictures()
        const made = yield* drawing.pageToPng(pages, index, sharpness, fonts)
        return (
          made ??
          refuse(
            'invalid',
            pages.count === 0
              ? 'There is nothing to draw here'
              : `There is no page ${index + 1}. The last one is ${pages.count}`,
          )
        )
      }),
    forChat: (pages) =>
      Effect.gen(function* () {
        return chat === undefined ? noPictures() : ((yield* chat.pageForChat(pages, fonts)) ?? noPictures())
      }),
    pdf: (pages, title, made = new Date()) =>
      Effect.gen(function* () {
        if (pages.count === 0) return refuse('invalid', 'There is nothing to print here')
        return drawing === undefined && hasPictures(pages)
          ? noPictures()
          : yield* pagesToPdf(pages, fonts, { title, made })
      }),
  }
})
