import { PictureCrop } from './picture-crop.tsx'
import { Amount, type FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { z } from 'zod'
import { withinCrop } from '../model/image-geometry.ts'
import { jpegSize } from '../model/jpeg.ts'
import type { PdfDocument } from '../model/pdf-document.ts'
import { ImageId } from '../model/placed-image.ts'
import { Frame } from '../model/text-box.ts'

const details = z.object({
  revision: z.int(),
  next: z.string().optional(),
  objects: z
    .array(
      z.object({
        id: ImageId,
        pdf: z.object({
          width: z.number().positive(),
          height: z.number().positive(),
          matrix: z.array(z.number()).length(6),
          placement: z.object({
            box: Frame,
            clip: Frame.optional(),
            angle: Amount,
            pixels: z.object({ width: z.int().positive(), height: z.int().positive() }),
          }),
        }),
      }),
    )
    .max(128),
})
type Image = z.infer<typeof details>['objects'][number]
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
  const submit = async () => {
    const parsed = Frame.safeParse({
      x: Number(box.x),
      y: Number(box.y),
      width: Number(box.width),
      height: Number(box.height),
    })
    if (!parsed.success) return report('Use whole points and a positive size.')
    const frame = parsed.data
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
    if (!ImageId.safeParse(id).success) return report('Use i_ followed by letters or digits for the image ID.')
    if (file === undefined || file.size > 512 * 1024) return report('Choose a baseline JPEG up to 512 KiB.')
    wait(true)
    try {
      const bytes = new Uint8Array(await file.arrayBuffer())
      if (jpegSize(bytes) === undefined) return report('Choose a complete baseline JPEG up to 512 KiB.')
      const asset = await host.sendFile({ name: file.name, size: bytes.length, bytes: async () => bytes })
      const problem = host.edit([{ edit: 'insertImage', page, id, asset, box: frame }], 'Insert PDF image', revision)
      report(problem?.refusal.message)
    } catch (reason) {
      report(reason instanceof Error ? reason.message : 'Could not upload the JPEG.')
    } finally {
      wait(false)
    }
  }
  return (
    <form
      className="pdf-image-placement"
      onSubmit={(event) => {
        event.preventDefault()
        void submit()
      }}
    >
      {image === undefined ? (
        <>
          <label>
            JPEG file{' '}
            <input
              type="file"
              accept="image/jpeg"
              required
              onChange={(event) => {
                pick(event.currentTarget.files?.[0])
                report(undefined)
              }}
            />
          </label>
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
    let current = true
    const read = async () => {
      const { host, page, revision } = props
      let after: string | undefined
      let count = 0
      do {
        const data = await host.ask(
          'fetch',
          { id: host.view().id, what: 'object', place: 'pdf.images ' + page, limit: 128, after },
          details,
        )
        if (!current) return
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
      fail('The image changed. Select it again.')
    }
    const report = (reason: unknown): void => {
      if (current) fail(reason instanceof Error ? reason.message : 'Unable to inspect this image.')
    }
    void read().catch(report)
    return () => {
      current = false
    }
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
