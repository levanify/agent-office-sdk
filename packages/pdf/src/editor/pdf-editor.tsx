import { Effect } from 'effect'
import { isRefusal } from '@office/core'
import { isApple, usePart, useRead } from '@office/draw/editor'
import { useState, type KeyboardEvent, type ReactNode } from 'react'
import { pdfPageAt } from '../model/page-request.ts'
import {
  canEdit,
  hasChanges,
  send,
  sendDraft,
  type Chosen,
  type Desk,
  type Mode,
  type Pen,
  type TextDraft,
} from './desk.ts'
import { FindText, type Highlight } from './find-text.tsx'
import { FormatBar } from './format-bar.tsx'
import { placements } from './image-controls.tsx'
import { Kept, type Host } from './kept.ts'
import { everything } from './letter-range.ts'
import { pageReads, type Area } from './page-reads.ts'
import { PageSheet } from './page-sheet.tsx'
import { PageView } from './page-view.ts'
import { pictureAt } from './picture-layer.tsx'
import { ReaderBar } from './reader-bar.tsx'
import { copyLetters } from './selection-card.tsx'
import { SideBar } from './side-bar.tsx'
import { ToolsPanel } from './tools-panel.tsx'

const freshPen: Pen = Object.freeze({ color: '#1F5EFF', width: 2, paths: [] })
const firstPage = (place: string): number => {
  const request = pdfPageAt(place)
  return isRefusal(request) ? 1 : request.page
}
const artOf = (host: Host) =>
  new Kept(host, (place) => {
    const { revision } = host.view()
    return Effect.map(placements(host, place, revision), (value) => ({ revision, value }))
  })

function useDesk(host: Host, count: number, place: string) {
  const [view] = useState(() => new PageView(count, firstPage(place)))
  const [reads] = useState(() => pageReads(host, view.setSizes))
  const [arts] = useState(() => artOf(host))
  const [mode, enter] = useState<Mode>('select')
  const [chosen, choose] = useState<Chosen>()
  const [draft, write] = useState<TextDraft>()
  const [settling, settle] = useState<TextDraft>()
  const [pen, draw] = useState(freshPen)
  const [markColor, setMarkColor] = useState('#FFD94A')
  const [problem, report] = useState<string>()
  const { page } = usePart(view, 'view', view.now)
  const key = String(page)
  const { value: content } = usePart(reads.contents, key, () => reads.contents.read(key))
  const { value: sheets = [] } = usePart(reads.sheets, 'pages', () => reads.sheets.read('pages'))
  const finishDrawing = (): boolean => {
    const paths = pen.paths.filter((path) => path.length > 1)
    if (paths.length === 0 || pen.page === undefined) return true
    const { revision } = host.view()
    const stroke = { color: pen.color, width: pen.width }
    const isSent = send({ host, report }, 'Draw on a PDF', [
      { edit: 'ink', revision, page: pen.page, paths, stroke, ...(pen.id === undefined ? {} : { id: pen.id }) },
    ])
    if (isSent) draw({ ...pen, id: undefined, page: undefined, paths: [] })
    return isSent
  }
  const finish = (next?: TextDraft): boolean => {
    const isDone = draft !== undefined && next?.line !== undefined && next.line.id === draft.line?.id ? next : draft
    if (isDone !== undefined && hasChanges(isDone)) {
      if (!sendDraft({ host, report, reads }, isDone)) return false
      settle(isDone)
    }
    write(isDone === next ? undefined : next)
    if (next !== undefined) choose(undefined)
    return pen.paths.length === 0 || finishDrawing()
  }
  const choosing = (next: Mode): void => {
    if (!finish()) return
    choose(undefined)
    enter(next)
  }
  const desk: Desk = {
    host,
    reads,
    view,
    mode,
    count,
    isOrdinary: content?.isEditable === true,
    sheets,
    chosen,
    draft,
    settling,
    pen,
    markColor,
    choose,
    write,
    finish,
    draw,
    choosing,
    setMarkColor,
    report,
  }
  return { desk, arts, problem, page }
}

function pressed(desk: Desk, event: KeyboardEvent<HTMLElement>): boolean {
  const { chosen, choose, choosing, reads, view, host } = desk
  const isCommand = isApple() ? event.metaKey : event.ctrlKey
  const { page, zoom } = view.now()
  if (isCommand) {
    if (event.key === 'c' && chosen?.kind === 'letters') copyLetters(desk)
    else if (event.key === 'a') {
      const rows = reads.letters.read(String(page)).value ?? []
      if (rows.length > 0) choose({ kind: 'letters', page, range: everything(rows) })
    } else if (event.key.toLowerCase() === 'z') void (event.shiftKey ? host.redo() : host.undo())
    else if (event.key === '=' || event.key === '+') view.zoomTo(zoom * 1.25)
    else if (event.key === '-') view.zoomTo(zoom / 1.25)
    else if (event.key === '0') view.fitTo('width')
    else return false
    return true
  }
  if (event.key === 'Escape') {
    if (chosen === undefined) choosing('select')
    else choose(undefined)
    return true
  }
  if (event.key !== 'Backspace' && event.key !== 'Delete') return false
  const { revision } = host.view()
  if (chosen?.kind === 'mark' && canEdit(desk, 'removeAnnotation')) {
    if (send(desk, 'Remove a PDF mark', [{ edit: 'removeAnnotation', revision, id: chosen.id }])) choose(undefined)
    return true
  }
  if (chosen?.kind !== 'picture') return false
  const picture = pictureAt(reads.contents.read(String(chosen.page)).value, chosen.at)
  if (picture === undefined) return false
  const pictures = [{ id: picture.id, remove: true }]
  if (send(desk, 'Remove a picture from a PDF', [{ edit: 'editPagePictures', revision, page: chosen.page, pictures }]))
    choose(undefined)
  return true
}

const stampShape = (box: Area, { width, height }: { readonly width: number; readonly height: number }): ReactNode => (
  <svg aria-label="Stamp position" viewBox={`0 0 ${width} ${height}`}>
    <rect {...box} fill="none" stroke="#AC2136" />
  </svg>
)

function ArtLayer({
  art,
  picked,
  pick,
}: {
  readonly art: NonNullable<Effect.Success<ReturnType<typeof placements>>>
  readonly picked: string
  readonly pick: (id: string) => void
}): ReactNode {
  return (
    <svg viewBox={`0 0 ${art.width} ${art.height}`}>
      {art.images.map(({ id, matrix }) => (
        <rect
          key={id}
          className="pdf-art"
          data-picked={id === picked}
          width="1"
          height="1"
          transform={`matrix(${matrix.join(' ')})`}
          onClick={(event) => {
            event.stopPropagation()
            pick(id)
          }}
        />
      ))}
    </svg>
  )
}

function Reader({
  host,
  count,
  place: firstPlace,
}: {
  readonly host: Host
  readonly count: number
  readonly place: string
}): ReactNode {
  const { desk, arts, problem, page } = useDesk(host, count, firstPlace)
  const { view, sheets } = desk
  const revision = useRead(host, (v) => v.revision)
  const [hasSide, showSide] = useState(true)
  const [hasTools, showTools] = useState(false)
  const [match, found] = useState<Highlight>()
  const [picked, pick] = useState('')
  const [special, preview] = useState<string>()
  const [stamp, stamping] = useState<Area>()
  const { first, last } = usePart(view, 'view', view.now)
  const place = `page ${page}`
  const { value: art } = usePart(arts, place, () => arts.read(place))
  const isSpecial = special !== undefined && firstPage(special) === page
  const seek = (result: Highlight | undefined): void => {
    found(result)
    if (result !== undefined) view.goTo(result.page, Math.max(0, (result.match.quads[0]?.[1] ?? 0) - 120))
  }
  const shown = Array.from({ length: last - first + 1 }, (_, i) => first + i)
  return (
    <section className="pdf-reader" aria-label="PDF reader">
      <ReaderBar
        desk={desk}
        hasSide={hasSide}
        hasTools={hasTools}
        toggle={(part) => (part === 'side' ? showSide(!hasSide) : showTools(!hasTools))}
        find={<FindText key={revision} count={count} host={host} revision={revision} select={seek} />}
      />
      <FormatBar desk={desk} />
      {problem === undefined ? null : (
        <p className="pdf-problem" role="alert">
          {problem}
          <button type="button" onClick={() => desk.report(undefined)}>
            Dismiss
          </button>
        </p>
      )}
      <div className="pdf-middle">
        {hasSide ? <SideBar desk={desk} page={page} /> : null}
        <div
          className="pdf-pages"
          ref={view.attach}
          tabIndex={0}
          onKeyDown={(event) => {
            if (event.target !== event.currentTarget && event.target instanceof HTMLInputElement) return
            if (pressed(desk, event)) event.preventDefault()
          }}
        >
          <div className="pdf-papers" ref={view.hold} onClick={() => pick('')}>
            {shown.map((number) => (
              <PageSheet
                key={number}
                desk={desk}
                page={number}
                place={isSpecial && number === page ? special : `page ${number}`}
                match={match?.revision === revision && match.page === number ? match : undefined}
                outline={
                  number !== page ? null : (
                    <>
                      {stamp === undefined ? null : stampShape(stamp, sheets[page - 1] ?? { width: 612, height: 792 })}
                      {art === undefined || desk.isOrdinary || desk.mode !== 'select' ? null : (
                        <ArtLayer
                          art={art}
                          picked={picked}
                          pick={(id) => {
                            pick(id)
                            showTools(true)
                          }}
                        />
                      )}
                    </>
                  )
                }
              />
            ))}
          </div>
        </div>
        {hasTools ? (
          <ToolsPanel
            desk={desk}
            page={page}
            place={isSpecial ? special : place}
            revision={revision}
            art={art}
            picked={picked}
            pick={pick}
            preview={preview}
            match={seek}
            stamping={stamping}
            close={() => showTools(false)}
          />
        ) : null}
      </div>
    </section>
  )
}

export function PdfEditor({ host }: { readonly host: Host }): ReactNode {
  const { id, count, goTo } = useRead(host, (view) => ({
    id: view.id,
    count: view.reader.count,
    goTo: view.goTo,
  }))
  return <Reader key={`${id}/${goTo?.turn ?? 0}`} host={host} count={count} place={goTo?.place ?? 'page 1'} />
}
