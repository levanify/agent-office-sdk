import { LinkRegion } from './link-region.tsx'
import { isRefusal, type FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { asked, beginWith, notDone } from '@office/draw/editor/effect'
import { useState, type ReactNode } from 'react'
import { Effect, Schema } from 'effect'
import type { PdfDocument } from '../model/pdf-document.ts'
import { pdfPageAt } from '../model/page-request.ts'

type Host = FileHost<PdfDocument>
const area = Schema.Struct({
  id: Schema.String,
  pdf: Schema.Struct({
    width: Schema.Finite.check(Schema.isGreaterThan(0)),
    height: Schema.Finite.check(Schema.isGreaterThan(0)),
    link: Schema.Struct({
      target: Schema.optional(Schema.Int.check(Schema.isGreaterThan(0))),
      name: Schema.optional(Schema.String),
      url: Schema.optional(Schema.String),
      region: Schema.Struct({ left: Schema.Int, bottom: Schema.Int, right: Schema.Int, top: Schema.Int }),
      bounds: Schema.Tuple([
        Schema.Finite,
        Schema.Finite,
        Schema.Finite.check(Schema.isGreaterThan(0)),
        Schema.Finite.check(Schema.isGreaterThan(0)),
      ]),
    }),
  }),
})
const reply = Schema.Struct({
  revision: Schema.Int,
  objects: Schema.Array(area).check(Schema.isMaxLength(64)),
  next: Schema.optional(Schema.String),
})
type Area = typeof area.Type
function linkAreas(host: Host, place: string) {
  return Effect.gen(function* () {
    const page = pdfPageAt(place)
    if (isRefusal(page) || 'size' in page || page.region !== undefined || page.intent === 'print') return []
    const { id, revision } = host.view()
    const areas: Area[] = []
    let after: string | undefined
    do {
      const result = yield* asked(() =>
        host.ask(
          'fetch',
          { id, what: 'object', place: 'pdf.links ' + page.page, ...(after === undefined ? {} : { after }) },
          reply,
        ),
      )
      if (result.revision !== revision) return yield* notDone('The page changed. Reopen it to follow links.')
      areas.push(...result.objects)
      after = result.next
      if (after !== undefined && (result.objects.length === 0 || areas.length >= 4096))
        return yield* notDone('Cannot read all links.')
    } while (after !== undefined)
    return areas
  })
}

function Destination({
  host,
  area,
  index,
}: {
  readonly host: Host
  readonly area: Area
  readonly index: number
}): ReactNode {
  const [page, set] = useState(String(area.pdf.link.target))
  const [error, report] = useState<string>()
  const { ready, count, revision } = useRead(host, (v) => ({
    ready: v.connected && v.waiting === 0,
    count: v.reader.count,
    revision: v.revision,
  }))
  return (
    <form
      onSubmit={(event) => {
        event.preventDefault()
        const problem = host.edit(
          [{ edit: 'setLinkTarget', id: area.id, target: Number(page), revision }],
          'Change PDF link',
          revision,
        )
        report(problem?.refusal.message)
      }}
    >
      <label>
        Link {index} destination page{' '}
        <input
          type="number"
          min={1}
          max={count}
          required
          value={page}
          onChange={(event) => set(event.currentTarget.value)}
        />
      </label>
      <button type="submit" disabled={!ready || area.pdf.link.target === Number(page)}>
        Save link {index}
      </button>
      {error === undefined ? null : <span role="alert">{error}</span>}
    </form>
  )
}
export function usePageLinks(host: Host, place: string) {
  const [areas, show] = useState<readonly Area[]>([])
  const [editing, edit] = useState(false)
  const [selected, select] = useState<Area | 'add'>()
  const [error, warn] = useState<string>()
  const [load] = useState(() => () => beginWith(linkAreas(host, place), show, ({ message }) => warn(message)))
  const writer = useRead(host, (v) => v.role === 'editor' || v.role === 'owner')
  const canEdit = writer && host.canDo?.('setLinkTarget')
  const request = pdfPageAt(place)
  const page =
    isRefusal(request) || 'size' in request || request.region !== undefined || request.intent === 'print'
      ? undefined
      : request.page
  const manage = writer && host.canDo?.('setPdfLink')
  const controls = (
    <div ref={load}>
      {error === undefined ? null : <span role="alert">{error}</span>}
      {page !== undefined && manage ? (
        <nav aria-label="PDF link regions">
          <button type="button" onClick={() => select('add')}>
            Add link
          </button>
          {areas.map((item, i) => (
            <button key={item.id} type="button" onClick={() => select(item)}>
              Edit region {i + 1}
            </button>
          ))}
          {selected === undefined ? null : (
            <LinkRegion
              key={selected === 'add' ? 'new' : selected.id}
              host={host}
              page={page}
              current={selected === 'add' ? undefined : selected}
              close={() => select(undefined)}
            />
          )}
        </nav>
      ) : null}
      {canEdit && areas.some((item) => item.pdf.link.name === undefined && item.pdf.link.target !== undefined) ? (
        <nav aria-label="PDF links">
          <button type="button" aria-expanded={editing} onClick={() => edit(!editing)}>
            Edit links
          </button>
          {editing
            ? areas.map((item, i) =>
                item.pdf.link.name === undefined && item.pdf.link.target !== undefined ? (
                  <Destination key={item.id} host={host} area={item} index={i + 1} />
                ) : null,
              )
            : null}
        </nav>
      ) : null}
    </div>
  )
  return { controls }
}
