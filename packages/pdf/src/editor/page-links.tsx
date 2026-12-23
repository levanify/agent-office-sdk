import { LinkRegion } from './link-region.tsx'
import { isRefusal, type FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { z } from 'zod'
import type { PdfDocument } from '../model/pdf-document.ts'
import { pdfPageAt } from '../model/page-request.ts'

type Host = FileHost<PdfDocument>
const area = z.object({
  id: z.string(),
  pdf: z.object({
    width: z.number().positive(),
    height: z.number().positive(),
    link: z.object({
      target: z.int().positive().optional(),
      name: z.string().optional(),
      url: z.string().optional(),
      region: z.object({ left: z.int(), bottom: z.int(), right: z.int(), top: z.int() }),
      bounds: z.tuple([z.number(), z.number(), z.number().positive(), z.number().positive()]),
    }),
  }),
})
const reply = z.object({ revision: z.int(), objects: z.array(area).max(64), next: z.string().optional() })
type Area = z.infer<typeof area>
async function linkAreas(host: Host, place: string, current: () => boolean) {
  const page = pdfPageAt(place)
  if (isRefusal(page) || 'size' in page || page.region !== undefined || page.intent === 'print') return []
  const { id, revision } = host.view()
  const areas: Area[] = []
  let after: string | undefined
  do {
    const result = await host.ask(
      'fetch',
      { id, what: 'object', place: 'pdf.links ' + page.page, ...(after === undefined ? {} : { after }) },
      reply,
    )
    if (!current()) return []
    if (result.revision !== revision) throw Error('The page changed. Reopen it to follow links.')
    areas.push(...result.objects)
    after = result.next
    if (after !== undefined && (result.objects.length === 0 || areas.length >= 4096))
      throw Error('Cannot read all links.')
  } while (after !== undefined)
  return areas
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
export function usePageLinks(host: Host, place: string, turn: (target: number) => void) {
  const [areas, show] = useState<readonly Area[]>([])
  const [editing, edit] = useState(false)
  const [selected, select] = useState<Area | 'add'>()
  const [address, inspect] = useState<string>()
  const [error, warn] = useState<string>()
  const [load] = useState(() => () => {
    let current = true
    const report = (reason: unknown): void => {
      if (current) warn(reason instanceof Error ? reason.message : 'Could not read PDF links.')
    }
    void linkAreas(host, place, () => current).then((result) => {
      if (current) show(result)
    }, report)
    return () => {
      current = false
    }
  })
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
      {address === undefined ? null : <output>{address}</output>}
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
  const regions = areas.map(
    (
      {
        id,
        pdf: {
          width,
          height,
          link: {
            bounds: [x, y, w, h],
            target,
            name,
            url,
          },
        },
      },
      i,
    ) => {
      const label =
        url !== undefined
          ? 'Inspect web link ' + (i + 1)
          : name === undefined
            ? 'Link ' + (i + 1) + ' to page ' + target
            : name + ', page ' + target
      return (
        <button
          key={id}
          type="button"
          className="pdf-link"
          aria-label={label}
          title={label}
          style={{
            left: (x * 100) / width + '%',
            top: (y * 100) / height + '%',
            width: (w * 100) / width + '%',
            height: (h * 100) / height + '%',
          }}
          onClick={() => {
            if (url !== undefined) inspect(url)
            else if (target !== undefined) turn(target)
          }}
        />
      )
    },
  )
  return { controls, regions }
}
