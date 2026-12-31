import { PictureCrop } from './picture-crop.tsx'
import { readAs, Amount, type FileHost } from '@office/core'
import { ChooseFiles, useRead } from '@office/draw/editor'
import { asked, beginWith, notDone } from '@office/draw/editor/effect'
import { useState, type ReactNode } from 'react'
import { Effect, Result, Schema } from 'effect'
import { withinCrop } from '../model/image-geometry.ts'
import { jpegSize } from '../model/jpeg.ts'
import type { PdfDocument } from '../model/pdf-document.ts'
import { ImageId } from '../model/placed-image.ts'
import { Frame } from '../model/text-box.ts'

const details = Schema.Struct({
  revision: Schema.Int,
  next: Schema.optional(Schema.String),
  objects: Schema.Array(
    Schema.Struct({
      id: ImageId,
      pdf: Schema.Struct({
        width: Schema.Finite.check(Schema.isGreaterThan(0)),
        height: Schema.Finite.check(Schema.isGreaterThan(0)),
        matrix: Schema.Array(Schema.Finite).check(Schema.isBetweenLength(6, 6)),
        placement: Schema.Struct({
          box: Frame,
          clip: Schema.optional(Frame),
          angle: Amount,
          pixels: Schema.Struct({
            width: Schema.Int.check(Schema.isGreaterThan(0)),
            height: Schema.Int.check(Schema.isGreaterThan(0)),
          }),
        }),
      }),
    }),
  ).check(Schema.isMaxLength(128)),
})
type Image = (typeof details.Type)['objects'][number]
interface Props {
  readonly host: FileHost<PdfDocument>
  readonly revision: number
  readonly page: number
}
function Form({ host, revision, page, image }: { readonly image?: Image } & Props): ReactNode {
  const ready = useRead(host, (v) => v.connected && v.waiting === 0 && v.revision === revision)
  const [loading, wait] = useState(false)
  const [error, report] = useState<string>()
  const [file, pick] = useState<File>()
  const [entered, name] = useState<string>()
  const id = entered ?? 'i_p' + page + 'r' + (revision + 1)
  const [box, move] = useState(() => {
    const first = image?.pdf.placement.box ?? { x: 0, y: 0, width: 30, height: 40 }
    return { x: String(first.x), y: String(first.y), width: String(first.width), height: String(first.height) }
  })
  const submit = () => {
    const parsed = readAs(Frame, {
      x: Number(box.x),
      y: Number(box.y),
      width: Number(box.width),
      height: Number(box.height),
    })
    if (Result.isFailure(parsed)) return report('Use whole points and a positive size.')
    const frame = parsed.success
    if (image !== undefined) {
      const { width, height, matrix, placement } = image.pdf
      const size = matrix[0] === 0 ? { width: height, height: width } : { width, height }
      if (!withinCrop({ box: frame, angle: placement.angle }, size))
        return report('Fit all four corners inside the visible crop.')
      const problem = host.edit(
        [{ edit: 'setImageBounds', id: image.id, box: frame }],
        'Move or resize PDF image',
        revision,
      )
      report(problem?.refusal.message)
      return
    }
    if (Result.isFailure(readAs(ImageId, id))) return report('Use i_ followed by letters or digits for the image ID.')
    if (file === undefined || file.size > 512 * 1024) return report('Choose a baseline JPEG up to 512 KiB.')
    wait(true)
    const sent = Effect.gen(function* () {
      const bytes = new Uint8Array(yield* asked(() => file.arrayBuffer()))
      if (jpegSize(bytes) === undefined) return yield* notDone('Choose a complete baseline JPEG up to 512 KiB.')
      return yield* asked(() => host.sendFile({ name: file.name, size: bytes.length, bytes: async () => bytes }))
    })
    beginWith(
      sent,
      (asset) => {
        const problem = host.edit([{ edit: 'insertImage', page, id, asset, box: frame }], 'Insert PDF image', revision)
        report(problem?.refusal.message)
        wait(false)
      },
      ({ message }) => {
        report(message)
        wait(false)
      },
    )
  }
  return (
    <form
      className="pdf-image-placement"
      onSubmit={(event) => {
        event.preventDefault()
        submit()
      }}
    >
      {image === undefined ? (
        <>
          <ChooseFiles
            says="JPEG file"
            shown="Choose a JPEG file"
            accept="image/jpeg"
            chosen={file?.name}
            onFiles={([picked]) => {
              pick(picked)
              report(undefined)
            }}
          />
          <label>
            Image ID <input value={id} required maxLength={64} onChange={(event) => name(event.currentTarget.value)} />
          </label>
        </>
      ) : (
        <span>
          {image.pdf.placement.pixels.width} × {image.pdf.placement.pixels.height} pixels
        </span>
      )}
      <span>Points before page rotation</span>
      {(
        [
          ['x', 'left'],
          ['y', 'top'],
          ['width', 'width'],
          ['height', 'height'],
        ] as const
      ).map(([key, label]) => (
        <label key={key}>
          Image {label}{' '}
          <input
            type="number"
            required
            min={key === 'x' || key === 'y' ? 0 : 1}
            step={1}
            value={box[key]}
            onChange={(event) => move({ ...box, [key]: event.currentTarget.value })}
          />
        </label>
      ))}
      <button type="submit" disabled={loading || !ready}>
        {image === undefined ? 'Place image' : 'Move or resize image'}
      </button>
      {error === undefined ? null : <span role="alert">{error}</span>}
    </form>
  )
}
export function InsertPicture(props: Props): ReactNode {
  const [open, show] = useState(false)
  const allowed = useRead(props.host, (v) => v.role === 'owner' || v.role === 'editor')
  if (!allowed || !props.host.canDo?.('insertImage')) return null
  return (
    <>
      <button type="button" aria-expanded={open} onClick={() => show(!open)}>
        Insert image
      </button>
      {open ? <Form {...props} /> : null}
    </>
  )
}
export function ImageBounds({ selected, ...props }: Props & { readonly selected: string }): ReactNode {
  const [image, show] = useState<Image>()
  const [error, fail] = useState<string>()
  const [load] = useState(() => () => {
    const read = Effect.gen(function* () {
      const { host, page, revision } = props
      let after: string | undefined
      let count = 0
      do {
        const data = yield* asked(() =>
          host.ask(
            'fetch',
            { id: host.view().id, what: 'object', place: 'pdf.images ' + page, limit: 128, after },
            details,
          ),
        )
        if (data.revision !== revision) break
        const found = data.objects.find((item) => item.id === selected)
        if (found !== undefined) {
          show(found)
          return
        }
        count += data.objects.length
        after = data.next
        if (data.objects.length === 0) break
      } while (after !== undefined && count < 128)
      return yield* notDone('The image changed. Select it again.')
    })
    return beginWith(
      read,
      () => undefined,
      ({ message }) => fail(message),
    )
  })
  return (
    <div ref={load}>
      {error !== undefined ? (
        <span role="alert">{error}</span>
      ) : image === undefined ? (
        <span role="status">Loading image…</span>
      ) : (
        <>
          {props.host.canDo?.('setImageBounds') ? <Form {...props} image={image} /> : null}
          {props.host.canDo?.('imageCrop') ? (
            <PictureCrop
              {...props}
              selected={selected}
              pixels={image.pdf.placement.pixels}
              clip={image.pdf.placement.clip}
            />
          ) : null}
        </>
      )}
    </div>
  )
}
