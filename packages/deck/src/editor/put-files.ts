import { Effect } from 'effect'
import { pngRendition, asked, beginWith, type Asked } from '@office/draw/editor/effect'
import { vectorArt, vectorLimit } from '../model/vector-art.ts'
import type { DeckView } from './deck-view.ts'
import { addPicture, replacePicture, setBackground } from './raw-edits.ts'
import type { Point } from './states/dragging.ts'

const pictures = /^image\/(png|jpeg|gif|webp|bmp|svg\+xml|tiff|x-emf|x-wmf)$/
const nameOnly = (name: string): string => {
  const plain = name
    .replace(/\.[^.]*$/, '')
    .replace(/[_-]+/g, ' ')
    .trim()
  return plain === '' ? 'Picture' : plain
}
function sent(view: DeckView, file: File): Asked<string> {
  return asked(() =>
    view.host.sendFile({
      name: file.name === '' ? 'picture.png' : file.name,
      size: file.size,
      bytes: async () => new Uint8Array(await file.arrayBuffer()),
    }),
  )
}
interface PictureUploads {
  readonly upload: string
  readonly svg?: string
}
function artwork(view: DeckView, file: File): Asked<PictureUploads | undefined> {
  return Effect.gen(function* () {
    if (file.type !== 'image/svg+xml') return { upload: yield* sent(view, file) }
    const art = file.size > vectorLimit ? undefined : vectorArt(new Uint8Array(yield* asked(() => file.arrayBuffer())))
    if (art === undefined) {
      view.say('Use a static SVG up to 1 MiB with simple shapes, no links and pixel dimensions from 1 through 4096')
      return undefined
    }
    const png = yield* pngRendition(art.bytes)
    const name = nameOnly(file.name)
    const upload = yield* asked(() =>
      view.host.sendFile({ name: name + '.png', size: png.length, bytes: async () => png }),
    )
    const svg = yield* asked(() =>
      view.host.sendFile({ name: name + '.svg', size: art.bytes.length, bytes: async () => art.bytes }),
    )
    return { upload, svg }
  })
}
function put(view: DeckView, file: File, at: Point | undefined): Asked<void> {
  return Effect.gen(function* () {
    const { slide, shapes } = view.choice,
      spot = shapes[0] === undefined ? undefined : view.spot(shapes[0]),
      empty =
        spot?.kind === 'shape' &&
        spot.drawn?.text?.paragraphs.every((p) => p.runs.every((r) => r.text === '')) === true &&
        view.isPlaceholder(spot.id)
    view.say('Adding the picture')
    const media = yield* artwork(view, file)
    if (media === undefined) return
    const add = addPicture(
      empty && at === undefined ? view.addressOf(spot.id) : slide,
      media.upload,
      nameOnly(file.name),
      at,
    )
    if (view.editNew([{ ...add, ...media }], 'Add a picture')) view.say(undefined)
  })
}
export function putFiles(view: DeckView, files: readonly File[], at?: Point): void {
  const good = files.filter((f) => pictures.test(f.type))
  if (!view.canEdit) {
    view.say('You can look at this file, and not change it')
    return
  }
  if (good.length === 0) {
    if (files.length > 0) view.say('Only pictures can be put on a slide here')
    return
  }
  const report = (): void => {
    view.say('We could not send that picture. Try it again')
  }
  beginWith(
    Effect.forEach(good, (file) => put(view, file, at), { discard: true }),
    () => undefined,
    report,
  )
}
export function putInstead(view: DeckView, picture: string, file: File): void {
  const report = (): void => {
    view.say('We could not send that picture. Try it again')
  }
  view.say('Replacing the picture')
  beginWith(
    artwork(view, file),
    (media) => {
      if (
        media !== undefined &&
        view.edit([{ ...replacePicture(picture, media.upload), ...media }], 'Replace a picture')
      )
        view.say(undefined)
    },
    report,
  )
}
export function putBackground(view: DeckView, file: File): void {
  const report = (): void => {
      view.say('We could not send that picture. Try it again')
    },
    { slides } = view.choice
  view.say('Sending the picture')
  beginWith(
    sent(view, file),
    (upload) => {
      if (view.edit([setBackground(slides, { upload })], 'Background')) view.say(undefined)
    },
    report,
  )
}
