import { frameIn, pointIn, takeKeys, usePart } from '@office/draw/editor'
import { useState, type MouseEvent, type PointerEvent, type ReactNode } from 'react'
import type { Desk, Point } from './desk.ts'
import { boxesIn, placeAt, rowAt, wordAt, type LetterPlace } from './letter-range.ts'
import type { Area, Letters, Sheet } from './page-reads.ts'

export function pagePoint(
  event: MouseEvent<Element>,
  { width, height }: Pick<Sheet, 'width' | 'height'>,
  element: Element = event.currentTarget,
): Point {
  const frame = frameIn(element, element)
  const { x, y } = pointIn(element, event)
  return { x: (x * width) / frame.width, y: (y * height) / frame.height }
}
const holds = ({ x, y, width, height }: Area, at: Point, room: number): boolean =>
  at.x >= x - room && at.x <= x + width + room && at.y >= y - room && at.y <= y + height + room

const noLetters: readonly Letters[] = Object.freeze([])

export function LettersLayer({
  desk,
  page,
  sheet,
}: {
  readonly desk: Desk
  readonly page: number
  readonly sheet: Pick<Sheet, 'width' | 'height'>
}): ReactNode {
  const { reads, chosen, choose } = desk
  const key = String(page)
  const { value: rows = noLetters } = usePart(reads.letters, key, () => reads.letters.read(key))
  const { value: marks = [] } = usePart(reads.marks, key, () => reads.marks.read(key))
  const [begun, begin] = useState<LetterPlace>()
  const range = chosen?.kind === 'letters' && chosen.page === page ? chosen.range : undefined
  const picked = chosen?.kind === 'mark' && chosen.page === page ? marks.find(({ id }) => id === chosen.id) : undefined
  const start = (event: PointerEvent<SVGSVGElement>): void => {
    if (event.button !== 0) return
    takeKeys(event.currentTarget.closest<HTMLElement>('.pdf-pages') ?? undefined)
    const at = pagePoint(event, sheet)
    const place = placeAt(rows, at)
    if (place === undefined) {
      choose(undefined)
      return
    }
    if (event.shiftKey && range !== undefined) {
      choose({ kind: 'letters', page, range: { from: range.from, to: place } })
      return
    }
    event.currentTarget.setPointerCapture(event.pointerId)
    begin(place)
    choose(undefined)
  }
  const widen = (event: MouseEvent<SVGSVGElement>): void => {
    const place = event.detail > 1 && !event.shiftKey ? placeAt(rows, pagePoint(event, sheet)) : undefined
    if (place === undefined) return
    choose({ kind: 'letters', page, range: event.detail === 2 ? wordAt(rows, place) : rowAt(rows, place) })
  }
  const move = (event: PointerEvent<SVGSVGElement>): void => {
    if (begun === undefined) return
    const place = placeAt(rows, pagePoint(event, sheet))
    if (place === undefined || (place.row === begun.row && place.letter === begun.letter)) return
    choose({ kind: 'letters', page, range: { from: begun, to: place } })
  }
  const end = (event: PointerEvent<SVGSVGElement>): void => {
    if (begun === undefined) return
    begin(undefined)
    if (range !== undefined) return
    const at = pagePoint(event, sheet)
    const mark = marks.findLast(({ boxes }) => boxes.some((box) => holds(box, at, 1.5)))
    if (mark !== undefined) choose({ kind: 'mark', page, id: mark.id, at })
  }
  return (
    <svg
      className="pdf-letters"
      aria-hidden="true"
      viewBox={`0 0 ${sheet.width} ${sheet.height}`}
      onPointerDown={start}
      onClick={widen}
      onPointerMove={move}
      onPointerUp={end}
      onPointerCancel={() => begin(undefined)}
    >
      <rect className="pdf-behind" width={sheet.width} height={sheet.height} />
      {rows.map((row) => (
        <rect
          key={row.start}
          className="pdf-row"
          x={row.at.at(0)}
          y={row.y}
          width={Math.max(0, (row.at.at(-1) ?? 0) - (row.at.at(0) ?? 0))}
          height={row.height}
        />
      ))}
      {range === undefined
        ? null
        : boxesIn(rows, range).map((box) => <rect key={box.y + '/' + box.x} className="pdf-chosen" {...box} />)}
      {picked?.boxes.map((box) => (
        <rect key={box.x + '/' + box.y} className="pdf-picked" {...box} />
      ))}
    </svg>
  )
}
