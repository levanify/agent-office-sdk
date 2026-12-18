import type { DeckView } from './deck-view.ts'
import { addPicture, replacePicture, setBackground } from './raw-edits.ts'
import type { Point } from './states/dragging.ts'

const pictures = /^image\/(png|jpeg|gif|webp|bmp|svg\+xml|tiff|x-emf|x-wmf)$/
const nameOnly = (name: string): string => { const plain = name.replace(/\.[^.]*$/, '').replace(/[_-]+/g, ' ').trim(); return plain === '' ? 'Picture' : plain }
async function sent(view: DeckView, file: File): Promise<string> { return view.host.sendFile({ name: file.name === '' ? 'picture.png' : file.name, size: file.size, bytes: async () => new Uint8Array(await file.arrayBuffer()) }) }
async function put(view: DeckView, file: File, at: Point | undefined): Promise<void> {
  const { slide, shapes } = view.choice, spot = shapes[0] === undefined ? undefined : view.spot(shapes[0]), empty = spot?.kind === 'shape' && spot.drawn?.text?.paragraphs.every((p) => p.runs.every((r) => r.text === '')) === true && view.isPlaceholder(spot.id)
  view.say('Adding the picture')
  const upload = await sent(view, file)
  view.editNew([addPicture(empty && at === undefined ? view.addressOf(spot.id) : slide, upload, nameOnly(file.name), at)], 'Add a picture')
  view.say(undefined)
}
export function putFiles(view: DeckView, files: readonly File[], at?: Point): void {
  const good = files.filter((f) => pictures.test(f.type))
  if (!view.canEdit) { view.say('You can look at this file, and not change it'); return }
  if (good.length === 0) { if (files.length > 0) view.say('Only pictures can be put on a slide here'); return }
  const work = async (): Promise<void> => { for (const file of good) await put(view, file, at) }
  const report = (): void => { view.say('We could not send that picture. Try it again') }
  work().catch(report)
}
export function putInstead(view: DeckView, picture: string, file: File): void {
  const report = (): void => { view.say('We could not send that picture. Try it again') }
  view.say('Replacing the picture')
  sent(view, file).then((upload) => { if (view.edit([replacePicture(picture, upload)], 'Replace a picture')) view.say(undefined) }, report)
}
export function putBackground(view: DeckView, file: File): void {
  const report = (): void => { view.say('We could not send that picture. Try it again') }, { slides } = view.choice
  view.say('Sending the picture')
  sent(view, file).then((picture) => { if (view.edit([setBackground(slides, { picture })], 'Background')) view.say(undefined) }, report)
}
