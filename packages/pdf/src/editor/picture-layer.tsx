import { usePart } from '@office/draw/editor'
import { useState, type CSSProperties, type PointerEvent, type ReactNode } from 'react'
import { degreesTo } from '@office/draw'
import { send, type Desk, type Point } from './desk.ts'
import { pagePoint } from './letters-layer.tsx'
import type { Area, Content, Picture, Sheet } from './page-reads.ts'

export type Corner = 'nw' | 'ne' | 'sw' | 'se'
type Pull = 'move' | 'turn' | Corner
interface Held {
  readonly pull: Pull
  readonly from: Point
  readonly box: Area
  readonly angle: number
}
const corners: readonly Corner[] = Object.freeze(['nw', 'ne', 'sw', 'se'])
const smallest = 6

export const middleOf = ({ x, y, width, height }: Area): Point => ({ x: x + width / 2, y: y + height / 2 })

export function pictureAt(content: Content | undefined, at: Point): Picture | undefined {
  const away = ({ box }: Picture): number => {
    const { x, y } = middleOf(box)
    return Math.hypot(x - at.x, y - at.y)
  }
  const nearest = content?.pictures.toSorted((a, b) => away(a) - away(b)).at(0)
  return nearest !== undefined && away(nearest) < 12 ? nearest : undefined
}

const isApart = (a: Area, b: Area): boolean =>
  Math.max(Math.abs(a.x - b.x), Math.abs(a.y - b.y), Math.abs(a.width - b.width), Math.abs(a.height - b.height)) > 0.5

function sized(box: Area, corner: Corner, by: Point, isFree: boolean): Area {
  const isWest = corner === 'nw' || corner === 'sw'
  const isNorth = corner === 'nw' || corner === 'ne'
  const wide = Math.max(smallest, box.width + (isWest ? -by.x : by.x))
  const high = Math.max(smallest, box.height + (isNorth ? -by.y : by.y))
  const share = Math.max(wide / box.width, high / box.height)
  const width = isFree ? wide : box.width * share
  const height = isFree ? high : box.height * share
  return {
    x: isWest ? box.x + box.width - width : box.x,
    y: isNorth ? box.y + box.height - height : box.y,
    width,
    height,
  }
}

function pulled(picture: Picture, held: Held, to: Point, isFree: boolean): Held {
  const by = { x: to.x - held.from.x, y: to.y - held.from.y }
  if (held.pull === 'move')
    return { ...held, box: { ...picture.box, x: picture.box.x + by.x, y: picture.box.y + by.y } }
  if (held.pull === 'turn') {
    const middle = middleOf(picture.box)
    const angle = (degreesTo(to.x - middle.x, to.y - middle.y) + 450) % 360
    return { ...held, angle: isFree ? Math.round(angle) : Math.round(angle / 15) * 15 }
  }
  return { ...held, box: sized(picture.box, held.pull, by, isFree) }
}

function PictureFrame({
  desk,
  page,
  sheet,
  picture,
  isChosen,
}: {
  readonly desk: Desk
  readonly page: number
  readonly sheet: Pick<Sheet, 'width' | 'height'>
  readonly picture: Picture
  readonly isChosen: boolean
}): ReactNode {
  const [held, hold] = useState<Held>()
  const { choose, finish } = desk
  const { box, angle } = held ?? picture
  const at = (event: PointerEvent<HTMLElement>): Point =>
    pagePoint(event, sheet, event.currentTarget.closest('.pdf-sheet') ?? undefined)
  const grab = (pull: Pull) => (event: PointerEvent<HTMLElement>) => {
    if (event.button !== 0) return
    event.stopPropagation()
    event.currentTarget.setPointerCapture(event.pointerId)
    finish()
    choose({ kind: 'picture', page, at: middleOf(picture.box) })
    hold({ pull, from: at(event), box: picture.box, angle: picture.angle })
  }
  const hands = (pull: Pull) => ({
    onPointerDown: grab(pull),
    onPointerMove: (event: PointerEvent<HTMLElement>) => {
      event.stopPropagation()
      if (held !== undefined) hold(pulled(picture, held, at(event), event.shiftKey))
    },
    onPointerUp: (event: PointerEvent<HTMLElement>) => {
      event.stopPropagation()
      if (held === undefined) return
      const isMoved = isApart(held.box, picture.box)
      if (!isMoved && held.angle === picture.angle) {
        hold(undefined)
        return
      }
      const { revision } = desk.host.view()
      const change = {
        id: picture.id,
        ...(isMoved ? { box: held.box } : {}),
        ...(held.angle === picture.angle ? {} : { angle: held.angle }),
      }
      const isSent = send(desk, 'Change a picture in a PDF', [
        { edit: 'editPagePictures', revision, page, pictures: [change] },
      ])
      if (isSent) choose({ kind: 'picture', page, at: middleOf(held.box) })
      else hold(undefined)
    },
    onPointerCancel: () => hold(undefined),
  })
  const style: CSSProperties = {
    left: `${(box.x * 100) / sheet.width}%`,
    top: `${(box.y * 100) / sheet.height}%`,
    width: `${(box.width * 100) / sheet.width}%`,
    height: `${(box.height * 100) / sheet.height}%`,
    transform: angle === 0 ? undefined : `rotate(${angle}deg)`,
  }
  return (
    <div className="pdf-picture" data-chosen={isChosen} style={style}>
      <button
        type="button"
        className="pdf-picture-body"
        aria-label="Picture on the page"
        aria-pressed={isChosen}
        {...hands('move')}
      />
      {isChosen ? (
        <>
          {corners.map((corner) => (
            <button
              key={corner}
              type="button"
              className="pdf-grip"
              data-corner={corner}
              aria-label={`Resize from ${corner}`}
              {...hands(corner)}
            />
          ))}
          <button type="button" className="pdf-grip" data-corner="turn" aria-label="Turn picture" {...hands('turn')} />
        </>
      ) : null}
    </div>
  )
}

export function PictureLayer({
  desk,
  page,
  sheet,
}: {
  readonly desk: Desk
  readonly page: number
  readonly sheet: Pick<Sheet, 'width' | 'height'>
}): ReactNode {
  const { reads, chosen } = desk
  const key = String(page)
  const { value, revision } = usePart(reads.contents, key, () => reads.contents.read(key))
  const picked = chosen?.kind === 'picture' && chosen.page === page ? pictureAt(value, chosen.at) : undefined
  return value?.pictures.map((picture) => (
    <PictureFrame
      key={`${picture.id} ${revision}`}
      desk={desk}
      page={page}
      sheet={sheet}
      picture={picture}
      isChosen={picture.id === picked?.id}
    />
  ))
}
