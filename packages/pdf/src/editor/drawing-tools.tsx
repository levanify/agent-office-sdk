import type { FileHost } from '@office/core'
import { frameIn, pointIn, useRead } from '@office/draw/editor'
import { useState, type PointerEvent, type ReactNode } from 'react'
import { z } from 'zod'
import type { PdfDocument } from '../model/pdf-document.ts'
import { Ink, Stamp, penPaths, template, box as stampBox, stroke } from '../model/page-drawing.ts'

type Host = FileHost<PdfDocument>
const item = z.object({
  id: z.string(),
  pdf: z.object({
    annotation: z.discriminatedUnion('kind', [
      z.object({ kind: z.literal('ink'), paths: penPaths, stroke }),
      z.object({
        kind: z.literal('stamp'),
        date: z.string().date(),
        template,
        box: stampBox,
        verified: z.literal(false),
      }),
    ]),
  }),
})
const reply = z.object({ revision: z.int(), objects: z.array(item), next: z.string().optional() })
const size = z.object({
  revision: z.int(),
  objects: z.array(z.object({ pdf: z.object({ width: z.number().positive(), height: z.number().positive() }) })),
})
type Found = z.infer<typeof reply>
type Path = Ink['paths'][number]
type StampInfo = Omit<Stamp, 'revision' | 'page'>
type Pen = Omit<Ink, 'revision' | 'page'>
type Field = { readonly width: number; readonly height: number }
function Canvas({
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
  const { paths, stroke } = pen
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
        if (drawing !== undefined || event.button !== 0 || paths.length >= 16) return
        draw(event.pointerId)
        change({ ...pen, paths: [...paths, [sample(event)]] })
      }}
      onPointerMove={(event) => {
        const path = paths.at(-1)
        if (drawing !== event.pointerId || path === undefined || path.length >= 512) return
        const next = sample(event),
          prior = path.at(-1)
        if (next.x === prior?.x && next.y === prior.y) return
        change({ ...pen, paths: [...paths.slice(0, -1), [...path, next]] })
      }}
      onPointerUp={() => draw(undefined)}
      onPointerLeave={() => draw(undefined)}
      onPointerCancel={() => draw(undefined)}
    >
      {paths.map((row: Path, i) =>
        row.map((p, j) => {
          const prior = row[j - 1]
          return prior === undefined ? null : (
            <line
              key={i + '-' + j}
              x1={prior.x}
              y1={prior.y}
              x2={p.x}
              y2={p.y}
              stroke={stroke.color}
              strokeWidth={stroke.width * Math.max(0.25, (prior.pressure + p.pressure) / 2)}
            />
          )
        }),
      )}
    </svg>
  )
}
function StampFields({ value, change }: { readonly value: StampInfo; readonly change: (v: StampInfo) => void }) {
  return (
    <>
      <label>
        Stamp template{' '}
        <select
          value={value.template}
          onChange={(e) => change({ ...value, template: template.parse(e.currentTarget.value) })}
        >
          {template.options.map((t) => (
            <option key={t}>{t}</option>
          ))}
        </select>
      </label>
      <label>
        Stamp date{' '}
        <input type="date" value={value.date} onChange={(e) => change({ ...value, date: e.currentTarget.value })} />
      </label>
      {(['x', 'y', 'width', 'height'] as const).map((k) => (
        <label key={k}>
          Stamp {k.toUpperCase()}{' '}
          <input
            type="number"
            value={value.box[k]}
            onChange={(e) => change({ ...value, box: { ...value.box, [k]: Number(e.currentTarget.value) } })}
          />
        </label>
      ))}
      <span>Visual stamp only. No signature or identity verification.</span>
    </>
  )
}
export function useDrawingTools(host: Host, page: number, place: string) {
  const revision = useRead(host, (v) => v.revision)
  const ready = useRead(host, (v) => v.connected && v.waiting === 0)
  const editor = useRead(host, (v) => v.role === 'editor' || v.role === 'owner')
  const [result, show] = useState<Found>()
  const [error, report] = useState<string>()
  const [busy, wait] = useState(false)
  const [pen, paint] = useState<Pen>()
  const [stamp, seal] = useState<StampInfo>()
  const [frame, measure] = useState<Field>()
  const allowed = (name: string) => editor && host.canDo?.(name)
  const request = async (after?: string) => {
    wait(true)
    report(undefined)
    try {
      const id = host.view().id
      const response = await host.ask(
        'fetch',
        { id, what: 'object', place: 'pdf.annotations ' + page, ...(after === undefined ? {} : { after }) },
        reply,
      )
      const bounds = await host.ask('fetch', { id, what: 'object', place: 'page ' + page }, size)
      if (response.revision !== revision || bounds.revision !== revision || bounds.objects[0] === undefined)
        throw Error('The page has changed. Read its annotations again.')
      measure(bounds.objects[0].pdf)
      show({ ...response, objects: [...(after === undefined ? [] : (result?.objects ?? [])), ...response.objects] })
    } catch (error) {
      report(error instanceof Error ? error.message : 'Could not read annotations.')
    } finally {
      wait(false)
    }
  }
  const edit = (next?: Pen | StampInfo) => {
    paint(next !== undefined && 'paths' in next ? next : undefined)
    seal(next !== undefined && 'date' in next ? next : undefined)
    report(undefined)
  }
  const save = () => {
    const input = pen ?? stamp
    if (input === undefined) return
    const command = pen === undefined ? 'stamp' : 'ink'
    const parsed = (pen === undefined ? Stamp : Ink).safeParse({ ...input, revision, page })
    if (!parsed.success)
      return report(
        pen === undefined
          ? 'Enter a calendar date and a box of at least 48 by 18 points.'
          : 'Draw at least two points per path and use a pen from 0.25 to 12 points.',
      )
    const problem = host.edit([{ edit: command, ...parsed.data }], 'Save PDF ' + command, revision)
    report(problem?.refusal.message)
  }
  if (place !== 'page ' + page || (!host.canDo?.('ink') && !host.canDo?.('stamp'))) return {}
  return {
    tools: (
      <div className="pdf-image-placement">
        <button
          type="button"
          aria-expanded={result !== undefined}
          disabled={!ready || busy}
          onClick={() => {
            if (result === undefined) void request()
            else {
              edit()
              show(undefined)
            }
          }}
        >
          Ink and stamps
        </button>
        {result === undefined ? null : (
          <fieldset disabled={!ready || busy}>
            {result.objects.map(({ id, pdf: { annotation: a } }) => (
              <div key={id}>
                <span>
                  {a.kind === 'stamp'
                    ? a.template + ' ' + a.date + ' · Visual stamp only'
                    : 'Ink · ' + a.paths.length + ' paths · ' + a.stroke.width + ' pt'}
                </span>
                {allowed(a.kind) ? (
                  <button
                    type="button"
                    onClick={() =>
                      edit(
                        a.kind === 'ink'
                          ? { id, paths: a.paths, stroke: a.stroke }
                          : { id, template: a.template, box: a.box, date: a.date },
                      )
                    }
                  >
                    Edit {a.kind} {id}
                  </button>
                ) : null}
              </div>
            ))}
            {result.next === undefined ? null : (
              <button type="button" onClick={() => void request(result.next)}>
                More annotations
              </button>
            )}
            {allowed('ink') ? (
              <button type="button" onClick={() => edit({ paths: [], stroke: { color: '#1647b4', width: 2 } })}>
                Draw ink
              </button>
            ) : null}
            {allowed('stamp') ? (
              <button
                type="button"
                onClick={() => edit({ template: 'RECEIVED', date: '', box: { x: 8, y: 8, width: 72, height: 30 } })}
              >
                Add stamp
              </button>
            ) : null}
            {stamp !== undefined ? <StampFields value={stamp} change={seal} /> : null}
            {pen !== undefined ? (
              <>
                <label>
                  Pen color{' '}
                  <input
                    type="color"
                    value={pen.stroke.color}
                    onChange={(e) => paint({ ...pen, stroke: { ...pen.stroke, color: e.currentTarget.value } })}
                  />
                </label>
                <label>
                  Pen width{' '}
                  <input
                    type="number"
                    min="0.25"
                    max="12"
                    step="0.25"
                    value={pen.stroke.width}
                    onChange={(e) => paint({ ...pen, stroke: { ...pen.stroke, width: Number(e.currentTarget.value) } })}
                  />
                </label>
                <button
                  type="button"
                  disabled={pen.paths.length === 0}
                  onClick={() => paint({ ...pen, paths: pen.paths.slice(0, -1) })}
                >
                  Remove last stroke
                </button>
              </>
            ) : null}
            {stamp === undefined && pen === undefined ? null : (
              <>
                <button type="button" onClick={save}>
                  Save {pen === undefined ? 'stamp' : 'ink'}
                </button>
                <button type="button" onClick={() => edit()}>
                  Cancel drawing
                </button>
              </>
            )}
          </fieldset>
        )}
        {error === undefined ? null : <span role="alert">{error}</span>}
      </div>
    ),
    overlay:
      frame === undefined || !ready || !editor ? null : pen !== undefined ? (
        <Canvas page={page} frame={frame} pen={pen} change={paint} />
      ) : stamp === undefined ? null : (
        <svg aria-label="Stamp position" viewBox={'0 0 ' + frame.width + ' ' + frame.height}>
          <rect {...stamp.box} fill="none" stroke="#AC2136" />
        </svg>
      ),
  }
}
