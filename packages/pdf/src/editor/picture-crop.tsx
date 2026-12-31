import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import type { FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import type { PdfDocument } from '../model/pdf-document.ts'
import { Frame } from '../model/text-box.ts'
import type { PlacedImage } from '../model/placed-image.ts'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly revision: number
  readonly selected: string
}
export function PictureCrop({
  host,
  revision,
  selected,
  pixels,
  clip,
}: Props & {
  readonly pixels: { readonly width: number; readonly height: number }
  readonly clip: PlacedImage['clip']
}): ReactNode {
  const ready = useRead(host, (v) => v.connected && v.waiting === 0 && v.revision === revision)
  const [error, report] = useState<string>()
  const [values, set] = useState(() => {
    const { x, y, width, height } = clip ?? { x: 0, y: 0, ...pixels }
    return { x: String(x), y: String(y), width: String(width), height: String(height) }
  })
  function apply(clear: boolean) {
    const parsed = readAs(
      Schema.NullOr(Frame),
      clear
        ? null
        : { x: Number(values.x), y: Number(values.y), width: Number(values.width), height: Number(values.height) },
    )
    if (Result.isFailure(parsed)) return report('Enter a rectangle in whole pixels.')
    const box = parsed.success
    if (box !== null && (box.x + box.width > pixels.width || box.y + box.height > pixels.height))
      return report('Keep the crop inside the source pixels.')
    const problem = host.edit(
      [{ edit: 'imageCrop', object: selected, clip: box }],
      clear ? 'Clear picture crop' : 'Crop PDF picture',
      revision,
    )
    report(problem?.refusal.message)
  }
  return (
    <form
      className="pdf-image-placement"
      onSubmit={(event) => {
        event.preventDefault()
        apply(false)
      }}
    >
      <span>Crop in source pixels. The full image remains recoverable.</span>
      {(
        [
          ['x', 'left'],
          ['y', 'top'],
          ['width', 'width'],
          ['height', 'height'],
        ] as const
      ).map(([key, label]) => (
        <label key={key}>
          Crop {label}{' '}
          <input
            type="number"
            required
            min={key === 'x' || key === 'y' ? 0 : 1}
            step={1}
            value={values[key]}
            onChange={(event) => set({ ...values, [key]: event.currentTarget.value })}
          />
        </label>
      ))}
      <button type="submit" disabled={!ready}>
        Apply crop
      </button>
      <button type="button" disabled={!ready || clip === undefined} onClick={() => apply(true)}>
        Clear crop
      </button>
      {error === undefined ? null : <span role="alert">{error}</span>}
    </form>
  )
}
export function PaintOrder({ host, revision, selected, ids }: Props & { readonly ids: readonly string[] }): ReactNode {
  const ready = useRead(host, (v) => v.connected && v.waiting === 0 && v.revision === revision)
  const [error, report] = useState<string>()
  const [others, change] = useState<readonly string[]>([])
  const objects = ids.filter((id) => id === selected || others.includes(id))
  const move = (position: 'front' | 'back') => {
    const problem = host.edit([{ edit: 'imageOrder', objects, position }], 'Reorder PDF pictures', revision)
    report(problem?.refusal.message)
  }
  return (
    <div className="pdf-image-placement">
      {ids.length <= 2 ? null : (
        <details>
          <summary>Move pictures together</summary>
          {ids.map((id, i) =>
            id === selected ? null : (
              <label key={id}>
                <input
                  type="checkbox"
                  checked={others.includes(id)}
                  onChange={(event) =>
                    change(event.currentTarget.checked ? [...others, id] : others.filter((entry) => entry !== id))
                  }
                />
                Picture {i + 1}
              </label>
            ),
          )}
        </details>
      )}
      <button type="button" disabled={!ready || objects.every((id, i) => ids[i] === id)} onClick={() => move('back')}>
        Send to back
      </button>
      <button
        type="button"
        disabled={!ready || objects.every((id, i) => ids[ids.length - objects.length + i] === id)}
        onClick={() => move('front')}
      >
        Bring to front
      </button>
      {error === undefined ? null : <span role="alert">{error}</span>}
    </div>
  )
}
