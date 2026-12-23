import { attribute, child, elementsOf, everyElement, type Element } from '@office/ooxml'
import { cropOf, noCrop } from '../../model/picture-tree.ts'
import { lengthOf, wholeOf } from '../../model/tree.ts'
import { isStorable, pictureData } from './drawn-codes.ts'
import { pngOfGif } from './gif-picture.ts'
import type { Media, SharedWriting } from './shared-writing.ts'

const emuPerTwip = 635
const within = (e: Element, name: string): Element | undefined => {
  for (const one of everyElement(e)) if (one.name === name) return one
  return undefined
}
export type PictureOrWords = { readonly at: number } | { readonly words: string }
const inWords = (words: string): PictureOrWords => ({ words: words === '' ? '' : `[${words}]` })
function storable(media: Media | undefined): Media | undefined {
  const png = media?.type.toLowerCase() === 'image/gif' ? pngOfGif(media.bytes) : undefined
  return png === undefined ? media : { bytes: png, type: 'image/png' }
}
function stored(
  shared: SharedWriting,
  path: string,
  relation: string | undefined,
  picture: {
    readonly width: number
    readonly height: number
    readonly words: string
    readonly holder: Element | undefined
  },
): PictureOrWords {
  const target = shared.parts.target(path, relation),
    media = target === undefined || target.external ? undefined : storable(shared.parts.media(target.target)),
    crop = picture.holder === undefined ? noCrop : (cropOf(picture.holder) ?? noCrop)
  if (media === undefined || !isStorable(media.type)) {
    shared.losses.add('a picture that the DOC format cannot hold')
    return inWords(picture.words)
  }
  const bytes = pictureData(
    {
      ...media,
      words: picture.words,
      crop,
      width: picture.width / Math.max(0.01, 1 - crop.left - crop.right),
      height: picture.height / Math.max(0.01, 1 - crop.top - crop.bottom),
    },
    shared.nextPicture(),
  )
  return bytes === undefined ? inWords(picture.words) : { at: shared.keep(bytes) }
}
export function drawingLetters(shared: SharedWriting, path: string, drawing: Element): readonly PictureOrWords[] {
  const frame = elementsOf(drawing)[0]
  if (frame === undefined) return []
  const extent = child(frame, 'wp:extent'),
    about = child(frame, 'wp:docPr'),
    words = attribute(about, 'descr') ?? attribute(about, 'title') ?? '',
    pictures = [...everyElement(frame)].filter((one) => one.name === 'pic:pic')
  if (attribute(about, 'hidden') === '1') return []
  if (pictures.length === 0) {
    if (within(frame, 'w:txbxContent') !== undefined) return []
    shared.losses.add('a drawing, whose description stays')
    return [inWords(words)]
  }
  if (frame.name === 'wp:anchor') shared.losses.add('the free position of a picture, which now stands in its line')
  return pictures.map((picture) => {
    const size = pictures.length === 1 ? undefined : within(picture, 'a:ext')
    return stored(shared, path, attribute(within(picture, 'a:blip'), 'r:embed'), {
      width: (wholeOf(attribute(size ?? extent, 'cx')) ?? 0) / emuPerTwip,
      height: (wholeOf(attribute(size ?? extent, 'cy')) ?? 0) / emuPerTwip,
      words,
      holder: picture,
    })
  })
}
export function oldDrawingLetters(shared: SharedWriting, path: string, holder: Element): readonly PictureOrWords[] {
  const image = within(holder, 'v:imagedata'),
    shape = within(holder, 'v:shape') ?? within(holder, 'v:rect'),
    style = new Map(
      (attribute(shape, 'style') ?? '').split(';').map((one) => {
        const [name = '', value = ''] = one.split(':')
        return [name.trim(), value.trim()] as const
      }),
    ),
    size = (name: string): number => (lengthOf(style.get(name)) ?? 72) * 20
  if (holder.name === 'w:object') shared.losses.add('an embedded object, whose picture stays')
  if (image === undefined) {
    if (within(holder, 'w:txbxContent') === undefined) shared.losses.add('a drawing')
    return []
  }
  return [
    stored(shared, path, attribute(image, 'r:id'), {
      width: size('width'),
      height: size('height'),
      words: attribute(shape, 'alt') ?? '',
      holder: undefined,
    }),
  ]
}
const drawnIn = (choices: Element): Element | undefined => child(choices, 'mc:Choice') ?? child(choices, 'mc:Fallback')
export function boxesIn(e: Element): readonly Element[] {
  return elementsOf(e).flatMap((one): readonly Element[] => {
    if (one.name === 'w:txbxContent') return [one]
    const inside = one.name === 'mc:AlternateContent' ? drawnIn(one) : one
    return inside === undefined ? [] : boxesIn(inside)
  })
}
