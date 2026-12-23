import { useState, type ReactNode } from 'react'
import type { RawEdit } from '@office/core'
import { boxes } from '../model/box-geometry.ts'
import { dimensions } from '../model/page-space.ts'
import type { PageEntry } from '../model/page-arrangement.ts'

interface Props {
  readonly first: PageEntry
  readonly ids: readonly string[]
  readonly disabled: boolean
  readonly submit: (input: RawEdit, label: string) => void
}
const values = (text: string) =>
  text
    .trim()
    .split(/[\s,]+/)
    .map((value) => Number(value))
export function BoxPreview({ first, ids, disabled, submit }: Props): ReactNode {
  const [visible, toggle] = useState(false)
  const [paper, setPaper] = useState(first.media?.join(' ') ?? '')
  const [clip, setClip] = useState(first.crop.join(' '))
  const [units, setUnits] = useState(String(first.unit))
  const media = values(paper),
    crop = values(clip),
    scale = Number(units)
  const pair = boxes(media, crop, scale)
  const size = pair === undefined ? undefined : dimensions({ ...pair.crop, angle: first.angle, unit: scale })
  const caption =
    size === undefined ? '' : Number(size.width.toFixed(3)) + ' × ' + Number(size.height.toFixed(3)) + ' pt'
  const frame =
    pair === undefined
      ? undefined
      : { width: pair.media.right - pair.media.left, height: pair.media.top - pair.media.bottom }
  return (
    <div>
      <button type="button" aria-expanded={visible} onClick={() => toggle(!visible)}>
        Page boxes
      </button>
      {visible ? (
        <fieldset>
          <legend>Page size and visible area</legend>
          <p>Enter left, bottom, right and top before rotation. Cropping does not redact content.</p>
          <label>
            Media rectangle{' '}
            <input maxLength={100} value={paper} onChange={(event) => setPaper(event.currentTarget.value)} />
          </label>
          <label>
            Crop rectangle{' '}
            <input maxLength={100} value={clip} onChange={(event) => setClip(event.currentTarget.value)} />
          </label>
          <label>
            Points per unit{' '}
            <input
              type="number"
              step="any"
              min={0}
              max={75000}
              value={units}
              onChange={(event) => setUnits(event.currentTarget.value)}
            />
          </label>
          {pair && frame ? (
            <figure>
              <svg
                role="img"
                aria-label={'Crop preview · ' + caption}
                width="160"
                height="110"
                viewBox={['0', '0', frame.width, frame.height].join(' ')}
              >
                <rect x={0} y={0} width={frame.width} height={frame.height} fill="#dbe3ed" />
                <rect
                  x={pair.crop.left - pair.media.left}
                  y={pair.media.top - pair.crop.top}
                  width={pair.crop.right - pair.crop.left}
                  height={pair.crop.top - pair.crop.bottom}
                  fill="#fff"
                  stroke="#174d95"
                  strokeWidth="2"
                  vectorEffect="non-scaling-stroke"
                />
              </svg>
              <figcaption>
                Page {first.page} after rotation · {caption}
              </figcaption>
            </figure>
          ) : (
            <p role="alert">Use a positive scale and a crop inside the media rectangle.</p>
          )}
          <p>
            {ids.length} selected. Keep editable objects inside the crop and use whole coordinates at scale 1 for these
            pages.
          </p>
          <button
            type="button"
            disabled={disabled || pair === undefined}
            onClick={() => submit({ edit: 'pageBoxes', ids, media, crop, scale }, 'Set PDF page boxes')}
          >
            Apply page boxes
          </button>
        </fieldset>
      ) : null}
    </div>
  )
}
