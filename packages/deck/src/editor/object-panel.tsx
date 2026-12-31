import { Effect } from 'effect'
import { useState, type ReactNode } from 'react'
import { ChooseFiles, Part, Press, saveFile, usePart, useRead } from '@office/draw/editor'
import { asked, beginWith, type Asked } from '@office/draw/editor/effect'
import { embeddedObject, objectFile } from '../model/embedded-object.ts'
import { shapesOn } from '../model/shapes.ts'
import type { DeckView } from './deck-view.ts'
import type { Open } from './panel-fields.tsx'
import { setObject } from './raw-edits.ts'

const largest = 50 * 1024 * 1024
const says = { spreadsheet: 'Excel workbook', document: 'Word document', deck: 'PowerPoint deck' } as const
const previews = { picture: 'Shown by a picture', icon: 'Shown by an icon', none: 'Shown without a picture' } as const

function uploaded(view: DeckView, file: File, embeds: boolean): Asked<string | undefined> {
  return Effect.gen(function* () {
    const bytes = file.size > largest ? undefined : new Uint8Array(yield* asked(() => file.arrayBuffer()))
    if (bytes === undefined || (embeds && objectFile(bytes) === undefined)) {
      view.say(
        embeds
          ? 'Choose a DOCX, XLSX or PPTX file of up to 50 MB without macros or a password'
          : 'Choose a picture of up to 50 MB',
      )
      return undefined
    }
    return yield* asked(() =>
      view.host.sendFile({ name: file.name, size: bytes.length, bytes: () => Promise.resolve(bytes) }),
    )
  })
}
const nameOf = (file: string): string =>
  file
    .replace(/\.[^.]*$/, '')
    .trim()
    .slice(0, 200)

export function ObjectPanel({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  const [sending, setSending] = useState(false)
  const slide = view.entry,
    [only, another] = look.shapes
  const { shape, object } = useRead(view.host, ({ reader }) => {
    const shape =
      only === undefined || another !== undefined || slide === undefined
        ? undefined
        : shapesOn(reader.tree(slide.path)).find((s) => s.id === only.id)
    return { shape, object: shape === undefined ? undefined : embeddedObject(reader, shape.element) }
  })
  if (!look.canEdit || !view.can('setObject') || slide === undefined || look.chosenSlides !== 1) return null
  if (only !== undefined && object === undefined) return null
  const send = (file: File, embeds: boolean, use: (upload: string) => void): void => {
    setSending(true)
    const report = () => {
      view.say('The upload failed. Try again')
    }
    const put = Effect.map(uploaded(view, file, embeds), (upload) => {
      if (upload !== undefined && view.canEdit && view.choice.slide === look.slide) use(upload)
    })
    const done = (): void => {
      setSending(false)
    }
    beginWith(put, done, () => {
      report()
      done()
    })
  }
  const files = '.docx,.xlsx,.pptx'
  if (only === undefined || shape === undefined || object === undefined)
    return (
      <Part title="Embedded file">
        <ChooseFiles
          says="Embed a file"
          accept={files}
          off={sending}
          onFiles={([file]) => {
            if (file === undefined) return
            send(file, true, (upload) => {
              const name = nameOf(file.name)
              view.editNew([setObject(look.slide, { upload, ...(name === '' ? {} : { name }) })], 'Embed a file')
            })
          }}
        />
        <p>Word, Excel and PowerPoint files are kept as they are. They are never opened or run here.</p>
      </Part>
    )
  const { file, bytes } = object,
    at = look.slide + '/' + only.id
  return (
    <Part title="Embedded file">
      <p>
        {object.linked ? 'Link to an outside file' : file === undefined ? 'Older or unknown file' : says[file.kind]}
        {bytes === undefined ? null : ` · ${Math.max(1, Math.round(bytes.length / 1024))} KB`}
      </p>
      <p>{previews[object.preview]}</p>
      {bytes === undefined ? null : (
        <Press
          says="Save a copy of the file"
          onPress={() => {
            saveFile(`${shape.name}.${file?.ending ?? 'bin'}`, bytes)
          }}
        />
      )}
      {object.linked ? null : (
        <ChooseFiles
          says="Replace the file"
          accept={files}
          off={sending}
          onFiles={([next]) => {
            if (next === undefined) return
            send(next, true, (upload) => {
              view.edit([setObject(at, { upload })], 'Replace an embedded file')
            })
          }}
        />
      )}
      {object.linked || file === undefined ? null : (
        <ChooseFiles
          says="Replace the preview"
          accept="image/png,image/jpeg,image/gif"
          off={sending}
          onFiles={([picture]) => {
            if (picture === undefined) return
            send(picture, false, (preview) => {
              view.edit([setObject(at, { preview })], 'Replace the preview of an embedded file')
            })
          }}
        />
      )}
      <p>Open a saved copy in its own application, then replace the file here.</p>
    </Part>
  )
}
