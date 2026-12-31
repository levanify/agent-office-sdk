import { isRefusal, refuse, type Refusal } from '@office/core'
import type { FontBook } from '../fonts/font-book.ts'
import type { Instruction, Pages } from '../model/drawing.ts'
import type { Canvas, PathMaker } from './canvas.ts'
import { openAnyPicture, type OpenedPicture, type PictureTools } from './opened-picture.ts'
import { PagePainter } from './page-painter.ts'

interface Pen<Path, Picture, Dots> extends Canvas<Path, Picture> {
  readonly drawImage: Canvas<Path, Picture>['drawImage'] &
    ((picture: Picture, x: number, y: number, width: number, height: number) => void)
  readonly putImageData: (dots: Dots, x: number, y: number) => void
  readonly getImageData: (x: number, y: number, width: number, height: number) => { readonly data: ArrayLike<number> }
}
interface Sheet<Path, Picture, Dots> {
  readonly width: number
  readonly height: number
  readonly getContext: (kind: '2d') => Pen<Path, Picture, Dots> | null
  readonly encode: ((format: 'png') => Promise<Uint8Array>) & ((format: 'jpeg', quality: number) => Promise<Uint8Array>)
}
interface Size {
  readonly width: number
  readonly height: number
}
export interface CanvasLibrary<Path extends PathMaker, Own, Loaded, Dots> {
  readonly Canvas: new (width: number, height: number) => Own & Sheet<Path, Own | Loaded, Dots>
  readonly Path2D: new (path?: string) => Path
  readonly ImageData: new (dots: Uint8ClampedArray<ArrayBuffer>, width: number, height: number) => Dots
  readonly loadImage: (bytes: Uint8Array) => Promise<Loaded & Size>
}
export interface DrawnWith<Path extends PathMaker, Own, Loaded, Dots> {
  readonly canvas: CanvasLibrary<Path, Own, Loaded, Dots>
  readonly fonts: FontBook
  readonly TextDecoder: new (encoding: string) => { readonly decode: (bytes: Uint8Array) => string }
}
export interface PictureOfPage {
  readonly bytes: Uint8Array
  readonly notExact: readonly string[]
}
export const mostDots = 60_000_000
const photoQuality = 92
const formats: ReadonlySet<string> = new Set(['png', 'jpeg'])
const keptAsTheyAre: ReadonlySet<string> = new Set(['image/png', 'image/jpeg'])
const named = (instructions: readonly Instruction[]): readonly string[] =>
  instructions.flatMap((i) =>
    i.kind === 'picture' ? [i.media] : i.kind === 'clip' || i.kind === 'group' ? named(i.inside) : [],
  )
export const mediaIn = (instructions: readonly Instruction[]): ReadonlySet<string> => new Set(named(instructions))

function penOf<Path, Picture, Dots>(sheet: Sheet<Path, Picture, Dots>): Pen<Path, Picture, Dots> {
  const pen = sheet.getContext('2d')
  if (pen === null) throw new Error('This canvas cannot be drawn on')
  return pen
}
export function pictureToolsWith<Path extends PathMaker, Own, Loaded, Dots>({
  canvas: { Canvas: OwnCanvas, ImageData, loadImage },
  TextDecoder,
}: Pick<DrawnWith<Path, Own, Loaded, Dots>, 'canvas' | 'TextDecoder'>): PictureTools<Own | Loaded> {
  const copied = (picture: Own | Loaded, width: number, height: number): Own & Sheet<Path, Own | Loaded, Dots> => {
    const sheet = new OwnCanvas(width, height)
    penOf(sheet).drawImage(picture, 0, 0, width, height)
    return sheet
  }
  return {
    decoded: async (bytes, type) => {
      const read = await loadImage(bytes).catch(() => refuse('unsupported', 'This picture cannot be read'))
      if (isRefusal(read) || read.width <= 0 || read.height <= 0) return undefined
      const { width, height } = read
      return { image: keptAsTheyAre.has(type) ? read : copied(read, width, height), width, height }
    },
    fromPixels: ({ data, width, height }) => {
      const sheet = new OwnCanvas(width, height)
      penOf(sheet).putImageData(new ImageData(data, width, height), 0, 0)
      return sheet
    },
    pixelsOf: (image, width, height) => ({
      width,
      height,
      data: new Uint8ClampedArray(penOf(copied(image, width, height)).getImageData(0, 0, width, height).data),
    }),
    close: () => undefined,
    words: (bytes, encoding) => new TextDecoder(encoding).decode(bytes),
  }
}
export async function openedPictures<Image>(
  pages: Pages,
  names: Iterable<string>,
  tools: PictureTools<Image>,
  fonts: FontBook,
): Promise<ReadonlyMap<string, OpenedPicture<Image>>> {
  const opened = await Promise.all(
    [...names].map(async (name): Promise<readonly [string, OpenedPicture<Image>] | undefined> => {
      const media = pages.media(name),
        picture = media === undefined ? undefined : await openAnyPicture(media.bytes, tools, fonts)
      return picture === undefined ? undefined : [name, picture]
    }),
  )
  return new Map(opened.filter((one) => one !== undefined))
}
export function pictureNotes(
  wanted: Iterable<string>,
  opened: ReadonlyMap<string, { readonly notes: readonly string[] }>,
): readonly string[] {
  return [
    ...new Set(
      [...wanted].flatMap(
        (name) =>
          opened.get(name)?.notes ?? [
            `The picture ${name.slice(name.lastIndexOf('/') + 1)} cannot be read, and is left out`,
          ],
      ),
    ),
  ]
}
export async function pagePicture<Path extends PathMaker, Own, Loaded, Dots>(
  pages: Pages,
  index: number,
  {
    scale = 2,
    format = 'png',
    ...drawn
  }: DrawnWith<Path, Own, Loaded, Dots> & { readonly scale?: number; readonly format?: 'png' | 'jpeg' },
): Promise<PictureOfPage | Refusal> {
  if (!Number.isInteger(index) || index < 0)
    return refuse('invalid', 'Give the page as a whole number. The first page is 0')
  const page = pages.page(index)
  if (page === undefined)
    return refuse(
      'invalid',
      pages.count === 0
        ? 'There is nothing to draw here'
        : `There is no page ${index + 1}. The last one is ${pages.count}`,
    )
  if (!Number.isFinite(scale) || scale <= 0) return refuse('invalid', 'Choose a scale above zero, such as 2')
  if (!formats.has(format)) return refuse('invalid', 'The format is png or jpeg')
  const { canvas, fonts } = drawn,
    names = mediaIn(page.instructions),
    opened = await openedPictures(pages, names, pictureToolsWith(drawn), fonts),
    fits = Math.min(scale, Math.sqrt(mostDots / Math.max(1, page.width * page.height))),
    sheet = new canvas.Canvas(Math.max(1, Math.round(page.width * fits)), Math.max(1, Math.round(page.height * fits))),
    pen = penOf(sheet)
  if (format === 'jpeg') {
    pen.fillStyle = '#FFFFFF'
    pen.fillRect(0, 0, sheet.width, sheet.height)
  }
  new PagePainter<Path, Own | Loaded>(
    { path: (path) => new canvas.Path2D(path), picture: (name) => opened.get(name) },
    fonts,
  ).page(pen, page, fits)
  return {
    bytes: format === 'jpeg' ? await sheet.encode('jpeg', photoQuality) : await sheet.encode('png'),
    notExact: [...page.notExact, ...pictureNotes(names, opened)],
  }
}
