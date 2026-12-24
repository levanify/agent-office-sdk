import { isRefusal } from '@office/core'
import { usePart } from '@office/draw/editor'
import type { PointerEvent, ReactNode } from 'react'
import { pdfRender } from '../model/page-request.ts'
import { wraps, type Desk } from './desk.ts'
import { DrawOn } from './draw-on.tsx'
import { FieldsLayer } from './fields-layer.tsx'
import { HighlightText, type Highlight } from './find-text.tsx'
import { LettersLayer, pagePoint } from './letters-layer.tsx'
import { LinksLayer } from './links-layer.tsx'
import { PictureLayer } from './picture-layer.tsx'
import { SelectionCard } from './selection-card.tsx'
import { DraftField, TextLayer, draftLook } from './text-layer.tsx'

interface Props {
  readonly desk: Desk
  readonly page: number
  readonly place: string
  readonly match: Highlight | undefined
  readonly outline: ReactNode
}
const paper = Object.freeze({
  id: '',
  width: 612,
  height: 792,
  matrix: Object.freeze([1, 0, 0, -1, 0, 792]),
  arrangement: Object.freeze({ angle: 0 }),
})
const sharpEnough = 1.4
const sharpest = 3

function Sharper({
  desk,
  page,
  by,
  revision,
}: {
  readonly desk: Desk
  readonly page: number
  readonly by: number
  readonly revision: number
}): ReactNode {
  const request = pdfRender({ page, scale: by })
  const place = isRefusal(request) ? `page ${page}` : request.place
  const { extraPictures } = desk.reads
  const { value, revision: drawn } = usePart(extraPictures, place, () => extraPictures.read(place))
  return value === undefined || drawn !== revision ? null : (
    <img alt="" src={`data:image/png;base64,${value.picture}`} />
  )
}

function Settling({
  desk,
  page,
  seen,
}: {
  readonly desk: Desk
  readonly page: number
  readonly seen: number
}): ReactNode {
  const { settling, host, view } = desk
  if (settling === undefined || settling.page !== page || seen > settling.revision) return null
  const { revision, waiting } = host.view()
  if (waiting === 0 && revision === settling.revision) return null
  return (
    <div
      className="pdf-writing"
      data-settling="true"
      data-wraps={wraps(settling)}
      style={draftLook(settling, view.now().scale)}
    >
      {settling.text}
    </div>
  )
}

export function PageSheet({ desk, page, place, match, outline }: Props): ReactNode {
  const { reads, view, count, mode, pen, draft, sheets } = desk
  const { scale, tops, width: across } = usePart(view, 'view', view.now)
  const { value, error, revision = 0 } = usePart(reads.pictures, place, () => reads.pictures.read(place))
  const sheet = sheets[page - 1] ?? paper
  const { width, height } = sheet
  const isDrawing = mode === 'draw' && (pen.page === undefined || pen.page === page || pen.paths.length === 0)
  const addText = (event: PointerEvent<HTMLElement>): void => {
    if (event.button !== 0) return
    event.preventDefault()
    if (mode === 'edit' || draft !== undefined) {
      desk.finish()
      desk.choose(undefined)
      if (mode === 'edit') return
    }
    const { x, y } = pagePoint(event, sheet)
    const look = { size: 12, color: '#000000', bold: false, italic: false, align: 'left' } as const
    const room = Math.max(60, Math.min(260, width - x - 12))
    if (draft === undefined)
      desk.write({ page, revision: desk.host.view().revision, text: '', ...look, x, y, width: room })
  }
  return (
    <div
      className="pdf-sheet"
      data-mode={mode}
      style={{
        top: tops[page - 1],
        left: (across - width * scale) / 2,
        width: width * scale,
        height: height * scale,
      }}
      onPointerDown={mode === 'edit' || mode === 'text' ? addText : undefined}
    >
      {value === undefined ? (
        <p role={error === undefined ? 'status' : 'alert'}>
          {error === undefined ? `Loading page ${page}…` : `Could not show page ${page}. ${error}`}
        </p>
      ) : (
        <>
          <img alt={`PDF page ${page} of ${count}`} src={`data:image/png;base64,${value.picture}`} />
          {scale > sharpEnough && place === `page ${page}` ? (
            <Sharper desk={desk} page={page} by={Math.min(sharpest, Math.ceil(scale * 2) / 2)} revision={revision} />
          ) : null}
          {mode === 'select' ? <LettersLayer desk={desk} page={page} sheet={sheet} /> : null}
          {mode === 'select' ? <LinksLayer desk={desk} page={page} sheet={sheet} /> : null}
          {mode === 'select' ? <FieldsLayer desk={desk} page={page} sheet={sheet} /> : null}
          {mode === 'edit' ? <PictureLayer desk={desk} page={page} sheet={sheet} /> : null}
          {mode === 'edit' ? <TextLayer desk={desk} page={page} sheet={sheet} /> : null}
          {isDrawing ? (
            <DrawOn page={page} frame={sheet} pen={pen} change={(next) => desk.draw({ ...next, page })} />
          ) : null}
          {match === undefined ? null : <HighlightText result={match} />}
          {outline}
          <Settling desk={desk} page={page} seen={revision} />
          {draft?.page === page ? <DraftField desk={desk} scale={scale} /> : null}
          <SelectionCard desk={desk} page={page} sheet={sheet} />
          {value.notExact?.map((note) => (
            <p key={note} className="pdf-note">
              {note}
            </p>
          ))}
        </>
      )}
    </div>
  )
}
