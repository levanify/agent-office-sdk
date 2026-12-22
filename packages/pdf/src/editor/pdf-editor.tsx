import { useState, type ReactNode } from 'react'
import { z } from 'zod'
import { isRefusal, type FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import type { PdfDocument } from '../model/pdf-document.ts'
import { pdfPageAt, pdfThumbnail } from '../model/page-request.ts'

type Host = FileHost<PdfDocument>
interface Props {
  readonly host: Host
  readonly count: number
  readonly place: string
}

const picture = z.object({ picture: z.string(), notExact: z.array(z.string()).optional() })
type Loaded = z.infer<typeof picture> | { readonly error: string }

function usePicture(host: Host, place: string) {
  const [loaded, show] = useState<Loaded>()
  const [start] = useState(() => () => {
    let open = true
    const report = (error: unknown): void => {
      if (open) show({ error: error instanceof Error ? error.message : 'Try again or choose another page' })
    }
    void host.ask('fetch', { id: host.view().id, what: 'picture', place }, picture).then((result) => {
      if (open) show(result)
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

function Page({ host, count, place, page }: Props & { readonly page: number }): ReactNode {
  const { loaded, start } = usePicture(host, place)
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
          <img alt={`PDF page ${page} of ${count}`} src={'data:image/png;base64,' + loaded.picture} />
          {loaded.notExact?.map((note) => (
            <p key={note}>{note}</p>
          ))}
        </>
      )}
    </div>
  )
}

function Reader({ host, count, place: initialPlace }: Props): ReactNode {
  const [at, choose] = useState(initialPlace)
  const request = pdfPageAt(at)
  const page = isRefusal(request) ? undefined : request.page
  const turn = (next: number) => {
    const target = 'page ' + next
    host.here(target)
    choose(target)
  }
  return (
    <section className="pdf-reader" aria-label="PDF reader">
      <nav aria-label="PDF pages">
        <button
          type="button"
          aria-label="Previous page"
          disabled={page === undefined || page <= 1}
          onClick={() => turn((page ?? 1) - 1)}
        >
          ‹
        </button>
        <span>
          Page {page ?? '–'} of {count}
        </span>
        <button
          type="button"
          aria-label="Next page"
          disabled={page === undefined || page >= count}
          onClick={() => turn((page ?? count) + 1)}
        >
          ›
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
        <Page key={at} host={host} count={count} page={page} place={at} />
      )}
      {page === undefined || page > count ? null : <Strip host={host} count={count} page={page} turn={turn} />}
    </section>
  )
}

export function PdfEditor({ host }: { readonly host: Host }): ReactNode {
  const { id, revision, count, goTo } = useRead(host, (view) => ({
    id: view.id,
    revision: view.revision,
    count: view.reader.count,
    goTo: view.goTo,
  }))
  return (
    <Reader
      key={id + '/' + revision + '/' + (goTo?.turn ?? 0)}
      host={host}
      count={count}
      place={goTo?.place ?? 'page 1'}
    />
  )
}
