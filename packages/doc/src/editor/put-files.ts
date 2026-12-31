import { Effect } from 'effect'
import type { Mark } from '../model/watermark.ts'
import { addAndSelectPicture } from './new-drawing.ts'
import { type Spot } from '@office/draw/editor'
import { asked, beginWith, type Asked } from '@office/draw/editor/effect'
import type { DocView } from './doc-view.ts'
import { addPicture, replacePicture } from './raw-edits.ts'
import { textIn } from './stretch-edits.ts'

const pictures = /^image\/(png|jpeg|gif|webp|bmp|svg\+xml|tiff|x-emf|x-wmf)$/
const nameOnly = (name: string): string => {
  const plain = name
    .replace(/\.[^.]*$/, '')
    .replace(/[_-]+/g, ' ')
    .trim()
  return plain === '' ? 'Picture' : plain
}
function sendPicture(view: DocView, file: File): Asked<string> {
  return asked(() =>
    view.host.sendFile({
      name: file.name === '' ? 'picture.png' : file.name,
      size: file.size,
      bytes: async () => new Uint8Array(await file.arrayBuffer()),
    }),
  )
}
export function putFiles(view: DocView, files: readonly File[], spot: Spot = view.writing.writer.state.head): void {
  const good = files.filter((f) => pictures.test(f.type))
  if (!view.canEdit) {
    view.say('You can look at this file, and not change it')
    return
  }
  if (good.length === 0) {
    if (files.length > 0) view.say('Only pictures can be put in a document here')
    return
  }
  const sent = Effect.forEach(good, (file) =>
    Effect.map(sendPicture(view, file), (upload) => ({ upload, description: nameOnly(file.name) })),
  )
  const put = (uploads: readonly { readonly upload: string; readonly description: string }[]): void => {
    const [first, ...others] = uploads,
      inside = textIn(view.doc, spot.block) === '',
      behind = { after: spot.block }
    if (first !== undefined) {
      const edit = addPicture(inside ? { in: spot.block } : behind, first)
      if (others.length === 0) addAndSelectPicture(view, edit, first.description)
      else view.edit([...others.toReversed().map((one) => addPicture(behind, one)), edit], 'Add pictures')
    }
    view.say(undefined)
  }
  const report = (): void => {
    view.say('We could not send that picture. Try it again')
  }
  view.say('Adding the picture')
  beginWith(Effect.map(sent, put), () => undefined, report)
}
export function putInstead(view: DocView, picture: string, file: File): void {
  const report = (): void => {
    view.say('We could not send that picture. Try it again')
  }
  view.say('Replacing the picture')
  beginWith(
    sendPicture(view, file),
    (upload) => {
      if (view.edit([replacePicture(picture, upload)], 'Replace a picture')) view.say(undefined)
    },
    report,
  )
}

export function watermarkPicture(view: DocView, file: File, opacity: number): Asked<Mark | undefined> {
  return Effect.gen(function* () {
    const version = view.host.view().version
    const upload = yield* sendPicture(view, file)
    if (view.host.view().version !== version || !view.canEdit) {
      view.say('The document changed. Choose the picture again')
      return undefined
    }
    return { kind: 'image', upload, description: nameOnly(file.name).slice(0, 200), opacity }
  })
}
