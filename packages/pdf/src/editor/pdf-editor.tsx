import { useDrawingTools } from './drawing-tools.tsx'
import { InsertPicture } from './image-placement.tsx'
import { ImportedText } from './import-controls.tsx'
import { StoryControls } from './story-controls.tsx'
import { LayerControls } from './layer-controls.tsx'
import { usePageLinks } from './page-links.tsx'
import { Bookmarks } from './bookmarks.tsx'
import { FindText, HighlightText, type Highlight } from './find-text.tsx'
import { PageControls } from './insert-page.tsx'
import { useState, type ReactNode } from 'react'
import { z } from 'zod'
import { isRefusal, type FileHost } from '@office/core'
import { pointIn, frameIn, useRead } from '@office/draw/editor'
import { imageAt } from '../model/image-geometry.ts'
import { ImageControls, placements } from './image-controls.tsx'
import type { PdfDocument } from '../model/pdf-document.ts'
import { pdfPageAt, pdfThumbnail } from '../model/page-request.ts'
type Host = FileHost<PdfDocument>
interface Props {
  readonly host: Host
  readonly count: number
  readonly place: string
}

const picture = z.object({ revision: z.int(), picture: z.string(), notExact: z.array(z.string()).optional() })
type Loaded =
  (z.infer<typeof picture> & { readonly page?: Awaited<ReturnType<typeof placements>> }) | { readonly error: string }

function usePicture(host: Host, place: string) {
  const [loaded, show] = useState<Loaded>()
  const [start] = useState(() => () => {
    let open = true
    const report = (error: unknown): void => {
      if (open) show({ error: error instanceof Error ? error.message : 'Try again or choose another page' })
    }
    void host.ask('fetch', { id: host.view().id, what: 'picture', place }, picture).then((result) => {
      if (!open) return
      if (place.startsWith('pdf.thumbnails ')) {
        show(result)
        return
      }
      void placements(host, place, result.revision).then((page) => {
        if (open) show({ ...result, page })
      }, report)
    }, report)
    return () => {
      open = false
    }
  })
  return { loaded, start }
}

function Preview({
  host,
  place,
  page,
  current,
  turn,
}: {
  readonly host: Host
  readonly place: string
  readonly page: number
  readonly current: boolean
  readonly turn: (page: number) => void
}): ReactNode {
  const { loaded, start } = usePicture(host, place)
  return (
    <button
      type="button"
      ref={start}
      aria-label={'Show page ' + page}
      aria-current={current ? 'page' : undefined}
      onClick={() => turn(page)}
    >
      {loaded === undefined ? (
        <span>…</span>
      ) : 'error' in loaded ? (
        <span title={loaded.error}>No preview</span>
      ) : (
        <img alt="" src={'data:image/png;base64,' + loaded.picture} />
      )}
      <span>{page}</span>
    </button>
  )
}

function Strip({
  host,
  count,
  page,
  turn,
}: {
  readonly host: Host
  readonly count: number
  readonly page: number
  readonly turn: (page: number) => void
}): ReactNode {
  const group = 4
  const first = Math.floor((page - 1) / group) * group + 1
  const after = Math.min(first + group, count + 1)
  return (
    <nav className="pdf-previews" aria-label="Page previews">
      {first > 1 ? (
        <button type="button" aria-label="Previous previews" onClick={() => turn(first - 1)}>
          ‹
        </button>
      ) : null}
      {Array.from({ length: after - first }, (_, i) => {
        const number = first + i
        const request = pdfThumbnail({ page: number, size: 90 })
        return isRefusal(request) ? (
          <span key={number} role="alert">
            {request.message}
          </span>
        ) : (
          <Preview key={number} page={number} place={request.place} host={host} current={number === page} turn={turn} />
        )
      })}
      {after <= count ? (
        <button type="button" aria-label="Next previews" onClick={() => turn(after)}>
          ›
        </button>
      ) : null}
    </nav>
  )
}

interface Camera {
  readonly place: string
  readonly zoom: number
  readonly x: number
  readonly y: number
}
interface History {
  readonly back: readonly Camera[]
  readonly current: Camera
  readonly forward: readonly Camera[]
}
function fit(place: string): Camera {
  return { place, zoom: 1, x: 0, y: 0 }
}
function Page({
  host,
  count,
  place,
  page,
  camera,
  match,
  move,
}: Props & {
  readonly page: number
  readonly match: Highlight | undefined
  readonly camera: Camera
  readonly move: (next: Camera) => void
}): ReactNode {
  const { loaded, start } = usePicture(host, place)
  const [chosen, select] = useState('')
  const drawing = useDrawingTools(host, page, place)
  const links = usePageLinks(host, place, (target) => move(fit('page ' + target)))
  const art = loaded === undefined || 'error' in loaded ? undefined : loaded.page
  const picked = art?.images.find((item) => item.id === chosen)
  return (
    <div className="pdf-paper" ref={start}>
      {loaded === undefined ? (
        <p role="status">Loading page {page}…</p>
      ) : 'error' in loaded ? (
        <p role="alert">
          Could not display page {page}. {loaded.error}
        </p>
      ) : (
        <>
          {drawing.tools}
          {links.controls}
          {art === undefined ? null : (
            <ImageControls
              page={page}
              host={host}
              images={art.images}
              revision={art.revision}
              selected={chosen}
              select={select}
            />
          )}
          <div
            className="pdf-canvas"
            style={{ transform: 'translate(' + camera.x + 'px, ' + camera.y + 'px) scale(' + camera.zoom + ')' }}
          >
            <img
              alt={`PDF page ${page} of ${count}`}
              src={'data:image/png;base64,' + loaded.picture}
              onClick={(event) => {
                if (art === undefined) return
                const view = frameIn(event.currentTarget, event.currentTarget)
                const point = pointIn(event.currentTarget, event)
                select(
                  imageAt(art.images, (point.x * art.width) / view.width, (point.y * art.height) / view.height) ?? '',
                )
              }}
              onDoubleClick={(event) => {
                const point = pointIn(event.currentTarget, event)
                const zoom = Math.min(16, camera.zoom * 1.5)
                const shift = 1 - zoom / camera.zoom
                move({ place, zoom, x: camera.x + point.x * shift, y: camera.y + point.y * shift })
              }}
            />
            {links.regions}
            {drawing.overlay}
            {match === undefined ? null : <HighlightText result={match} />}
            {picked === undefined || art === undefined ? null : (
              <svg aria-hidden="true" viewBox={'0 0 ' + art.width + ' ' + art.height}>
                <rect
                  width="1"
                  height="1"
                  transform={'matrix(' + picked.matrix.join(' ') + ')'}
                  fill="none"
                  stroke="#067b82"
                  strokeWidth="2"
                  vectorEffect="non-scaling-stroke"
                />
              </svg>
            )}
          </div>
          {loaded.notExact?.map((note) => (
            <p key={note}>{note}</p>
          ))}
        </>
      )}
    </div>
  )
}

function PageNumber({
  page,
  count,
  turn,
}: {
  readonly page: number
  readonly count: number
  readonly turn: (next: number) => void
}): ReactNode {
  const [number, choose] = useState(String(page))
  const [invalid, warn] = useState(false)
  return (
    <form
      noValidate
      onSubmit={(event) => {
        event.preventDefault()
        const next = Number(number)
        if (!Number.isSafeInteger(next) || next < 1 || next > count) warn(true)
        else {
          warn(false)
          turn(next)
        }
      }}
    >
      <input
        type="number"
        min={1}
        max={count}
        aria-label="Page number"
        value={number}
        onChange={(event) => {
          warn(false)
          choose(event.currentTarget.value)
        }}
      />{' '}
      of {count}
      {invalid ? <span role="alert">Choose a page from 1 to {count}</span> : null}
    </form>
  )
}

function Reader({ host, count, place: initialPlace }: Props): ReactNode {
  const revision = useRead(host, (v) => v.revision)
  const [match, select] = useState<Highlight>()
  const [history, show] = useState<History>(() => ({ back: [], current: fit(initialPlace), forward: [] }))
  const { back, current, forward } = history
  const { place: at, zoom } = current
  const request = pdfPageAt(at)
  const page = isRefusal(request) ? undefined : request.page
  const visit = (target: History): void => {
    if (target.current.place !== at) host.here(target.current.place)
    show(target)
  }
  const move = (next: Camera): void => {
    if (next.place !== at || next.zoom !== zoom || next.x !== current.x || next.y !== current.y)
      visit({ back: [...back, current].slice(-64), current: next, forward: [] })
  }
  const turn = (next: number): void => move(fit('page ' + next))
  const choose = (result: Highlight | undefined) => {
    select(result)
    if (result !== undefined) turn(result.page)
  }
  const earlier = back.at(-1)
  const later = forward.at(-1)
  const percent = Math.round(zoom * 100) + '%'
  return (
    <section className="pdf-reader" aria-label="PDF reader">
      <nav aria-label="PDF pages">
        <FindText key={revision} count={count} host={host} revision={revision} select={choose} />
        {page === undefined ? null : <ImportedText host={host} revision={revision} page={page} select={choose} />}
        <Bookmarks host={host} revision={revision} count={count} turn={turn} />
        <LayerControls host={host} revision={revision} place={at} preview={(place) => move(fit(place))} />
        {page === undefined ? null : <StoryControls host={host} page={page} revision={revision} />}
        {page === undefined ? null : (
          <InsertPicture key={page + ':' + revision} host={host} revision={revision} page={page} />
        )}
        <PageControls host={host} place={at} />
        <button
          type="button"
          aria-label="Back in PDF"
          disabled={!earlier}
          onClick={() => {
            if (earlier) visit({ back: back.slice(0, -1), current: earlier, forward: [...forward, current] })
          }}
        >
          ↶
        </button>
        <button
          type="button"
          aria-label="Forward in PDF"
          disabled={!later}
          onClick={() => {
            if (later) visit({ back: [...back, current], current: later, forward: forward.slice(0, -1) })
          }}
        >
          ↷
        </button>
        <button
          type="button"
          aria-label="Previous page"
          disabled={page === undefined || page <= 1}
          onClick={() => turn((page ?? 1) - 1)}
        >
          ‹
        </button>
        {page === undefined ? null : <PageNumber key={at} page={page} count={count} turn={turn} />}
        <button
          type="button"
          aria-label="Next page"
          disabled={page === undefined || page >= count}
          onClick={() => turn((page ?? count) + 1)}
        >
          ›
        </button>
        <button
          type="button"
          aria-label="Zoom out"
          disabled={zoom <= 0.25}
          onClick={() => move({ ...current, zoom: Math.max(0.25, zoom / 1.5) })}
        >
          −
        </button>
        <button type="button" aria-label={'Reset zoom, ' + percent} onClick={() => move(fit(at))}>
          {percent}
        </button>
        <button
          type="button"
          aria-label="Zoom in"
          disabled={zoom >= 16}
          onClick={() => move({ ...current, zoom: Math.min(16, zoom * 1.5) })}
        >
          +
        </button>
      </nav>
      {page === undefined || page > count ? (
        <p role="alert">
          This page is unavailable.{' '}
          <button type="button" onClick={() => turn(1)}>
            Open page 1
          </button>
        </p>
      ) : (
        <Page
          match={match?.revision === revision && match.page === page ? match : undefined}
          key={at + revision}
          host={host}
          count={count}
          page={page}
          place={at}
          camera={current}
          move={move}
        />
      )}
      {page === undefined || page > count ? null : (
        <Strip key={revision} host={host} count={count} page={page} turn={turn} />
      )}
    </section>
  )
}

export function PdfEditor({ host }: { readonly host: Host }): ReactNode {
  const { id, count, goTo } = useRead(host, (view) => ({
    id: view.id,
    count: view.reader.count,
    goTo: view.goTo,
  }))
  return <Reader key={id + '/' + (goTo?.turn ?? 0)} host={host} count={count} place={goTo?.place ?? 'page 1'} />
}
