import { PaintOrder } from './picture-crop.tsx'
import { ImageBounds } from './image-placement.tsx'
import type { FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { asked, notDone } from '@office/draw/editor/effect'
import { useState, type ReactNode } from 'react'
import { Effect, Schema } from 'effect'
import type { ImagePosition } from '../model/image-geometry.ts'
import type { PdfDocument } from '../model/pdf-document.ts'

const position = Schema.Struct({
  id: Schema.String,
  clip: Schema.optional(
    Schema.Struct({
      x: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThan(1)),
      y: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThan(1)),
      width: Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1)),
      height: Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1)),
    }),
  ),
  angle: Schema.Finite,
  matrix: Schema.Tuple([Schema.Finite, Schema.Finite, Schema.Finite, Schema.Finite, Schema.Finite, Schema.Finite]),
})
const details = Schema.Struct({
  revision: Schema.Int,
  objects: Schema.Array(
    Schema.Struct({
      pdf: Schema.Struct({
        width: Schema.Finite.check(Schema.isGreaterThan(0)),
        height: Schema.Finite.check(Schema.isGreaterThan(0)),
        images: Schema.optional(Schema.Array(position)),
      }),
    }),
  ),
})
export function placements(host: FileHost<PdfDocument>, place: string, revision: number) {
  return Effect.gen(function* () {
    const { id, role } = host.view()
    if (
      (role !== 'editor' && role !== 'owner') ||
      !['imageRotation', 'setImageBounds', 'imageCrop', 'imageOrder'].some((name) => host.canDo?.(name))
    )
      return undefined
    const page = yield* asked(() => host.ask('fetch', { id, place, what: 'object' }, details))
    const pdf = page.objects[0]?.pdf
    if (page.revision !== revision || pdf === undefined)
      return yield* notDone('The page changed. Open the page again to select an image.')
    return pdf.images === undefined ? undefined : { images: pdf.images, width: pdf.width, height: pdf.height, revision }
  })
}

interface Props {
  readonly page: number
  readonly host: FileHost<PdfDocument>
  readonly images: readonly ImagePosition[]
  readonly revision: number
  readonly selected: string
  readonly select: (id: string) => void
}

function Angle({
  host,
  revision,
  image,
}: {
  readonly host: FileHost<PdfDocument>
  readonly revision: number
  readonly image: ImagePosition
}): ReactNode {
  const [value, set] = useState(String(image.angle))
  const [error, report] = useState<string>()
  const ready = useRead(host, (v) => v.connected && v.waiting === 0 && v.revision === revision)
  return (
    <form
      onSubmit={(event) => {
        event.preventDefault()
        const angle = Number(value)
        if (!Number.isFinite(angle) || value.trim() === '' || Math.abs(angle) > 360) {
          report('Enter an angle from −360 to 360 degrees.')
          return
        }
        const problem = host.edit(
          [{ edit: 'imageRotation', object: image.id, angle, origin: 'center' }],
          'Rotate PDF image',
          revision,
        )
        report(problem?.refusal.message)
      }}
    >
      <label>
        Image angle{' '}
        <input
          value={value}
          type="number"
          min={-360}
          max={360}
          step="any"
          required
          onChange={(e) => set(e.currentTarget.value)}
        />
      </label>
      °
      <button type="submit" disabled={!ready || Number(value) === image.angle}>
        Rotate image
      </button>
      {error === undefined ? null : <span role="alert">{error}</span>}
    </form>
  )
}

export function ImageControls({ host, images, revision, selected, select, page }: Props): ReactNode {
  const image = images.find((item) => item.id === selected)
  return (
    <nav aria-label="Picture editing">
      <select aria-label="PDF image" value={selected} onChange={(event) => select(event.currentTarget.value)}>
        <option value="">Select a picture</option>
        {images.map((item, index) => (
          <option key={item.id} value={item.id}>
            Picture {index + 1} · {item.angle}°
          </option>
        ))}
      </select>
      {image === undefined || !host.canDo?.('imageRotation') ? null : (
        <Angle key={'angle/' + image.id} image={image} host={host} revision={revision} />
      )}
      {image === undefined || (!host.canDo?.('setImageBounds') && !host.canDo?.('imageCrop')) ? null : (
        <ImageBounds
          key={'bounds/' + image.id + ':' + revision}
          host={host}
          selected={image.id}
          revision={revision}
          page={page}
        />
      )}
      {image === undefined || images.length < 2 || !host.canDo?.('imageOrder') ? null : (
        <PaintOrder
          key={'order/' + image.id + ':' + revision}
          host={host}
          selected={image.id}
          revision={revision}
          ids={images.map((item) => item.id)}
        />
      )}
    </nav>
  )
}
