import { frameIn, pointIn } from '@office/draw/editor'
import { useState, type PointerEvent, type ReactNode } from 'react'
import type { Pen } from './desk.ts'

interface Field {
  readonly width: number
  readonly height: number
}
const mostPaths = 16
const mostPoints = 512
export function DrawOn({
  page,
  frame,
  pen,
  change,
}: {
  readonly page: number
  readonly frame: Field
  readonly pen: Pen
  readonly change: (value: Pen) => void
}): ReactNode {
  const [drawing, draw] = useState<number>()
  const { paths } = pen
  const sample = (event: PointerEvent<SVGSVGElement>) => {
    const box = frameIn(event.currentTarget, event.currentTarget)
    const { x, y } = pointIn(event.currentTarget, event)
    return {
      x: Math.round(((x * frame.width) / box.width) * 100) / 100,
      y: Math.round(((y * frame.height) / box.height) * 100) / 100,
      pressure: event.pressure,
    }
  }
  return (
    <svg
      role="img"
      aria-label={'Draw on PDF page ' + page}
      viewBox={'0 0 ' + frame.width + ' ' + frame.height}
      style={{ pointerEvents: 'auto', touchAction: 'none', cursor: 'crosshair' }}
      onPointerDown={(event) => {
        if (drawing !== undefined || event.button !== 0 || paths.length >= mostPaths) return
        draw(event.pointerId)
        change({ ...pen, paths: [...paths, [sample(event)]] })
      }}
      onPointerMove={(event) => {
        const path = paths.at(-1)
        if (drawing !== event.pointerId || path === undefined || path.length >= mostPoints) return
        const next = sample(event),
          prior = path.at(-1)
        if (next.x === prior?.x && next.y === prior.y) return
        change({ ...pen, paths: [...paths.slice(0, -1), [...path, next]] })
      }}
      onPointerUp={() => draw(undefined)}
      onPointerLeave={() => draw(undefined)}
      onPointerCancel={() => draw(undefined)}
    >
      {paths.map((row, i) =>
        row.map((p, j) => {
          const prior = row[j - 1]
          return prior === undefined ? null : (
            <line
              key={i + '-' + j}
              x1={prior.x}
              y1={prior.y}
              x2={p.x}
              y2={p.y}
              stroke={pen.color}
              strokeWidth={pen.width * Math.max(0.25, (prior.pressure + p.pressure) / 2)}
            />
          )
        }),
      )}
    </svg>
  )
}
