import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { IconPress, Press, usePart, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { Stamp, template, box as stampBox } from '../model/page-drawing.ts'
import { canEdit, send, type Desk } from './desk.ts'
import type { Area, Drawing, Sheet } from './page-reads.ts'

type Draft = Omit<Stamp, 'revision' | 'page'>
const fresh = ({ width: across, height: down }: Pick<Sheet, 'width' | 'height'>): Draft => {
  const width = Math.round(Math.max(48, Math.min(144, across * 0.4)))
  const inset = Math.round(Math.min(36, across * 0.06, down * 0.06))
  return {
    template: 'RECEIVED',
    date: '',
    box: Schema.decodeUnknownSync(stampBox)({
      x: inset,
      y: inset,
      width,
      height: Math.max(18, Math.round(width * 0.375)),
    }),
  }
}

function StampForm({
  desk,
  page,
  value,
  change,
}: {
  readonly desk: Desk
  readonly page: number
  readonly value: Draft
  readonly change: (draft: Draft | undefined) => void
}): ReactNode {
  const ready = useRead(desk.host, (v) => v.connected && v.waiting === 0)
  const save = (): void => {
    const { revision } = desk.host.view()
    const parsed = readAs(Stamp, { ...value, revision, page })
    if (Result.isFailure(parsed)) {
      desk.report('Enter a calendar date and a box of at least 48 by 18 points.')
      return
    }
    if (send(desk, 'Stamp a PDF', [{ edit: 'stamp', ...parsed.success }])) change(undefined)
  }
  return (
    <fieldset disabled={!ready}>
      <label>
        Stamp template{' '}
        <select
          value={value.template}
          onChange={(event) =>
            change({ ...value, template: Schema.decodeUnknownSync(template)(event.currentTarget.value) })
          }
        >
          {template.literals.map((name) => (
            <option key={name}>{name}</option>
          ))}
        </select>
      </label>
      <label>
        Stamp date{' '}
        <input
          type="date"
          value={value.date}
          onChange={(event) => change({ ...value, date: event.currentTarget.value })}
        />
      </label>
      {(['x', 'y', 'width', 'height'] as const).map((side) => (
        <label key={side}>
          Stamp {side.toUpperCase()}{' '}
          <input
            type="number"
            value={value.box[side]}
            onChange={(event) => change({ ...value, box: { ...value.box, [side]: Number(event.currentTarget.value) } })}
          />
        </label>
      ))}
      <span>Visual stamp only. No signature or identity verification.</span>
      <Press says="Save stamp" look="main" onPress={save} />
      <Press says="Cancel stamp" onPress={() => change(undefined)} />
    </fieldset>
  )
}

const says = (drawing: Drawing): string =>
  drawing.kind === 'stamp'
    ? `${drawing.template} ${drawing.date} · Visual stamp only`
    : `Drawing · ${drawing.paths.length} strokes · ${drawing.stroke.width} pt`

function DrawnRow({
  desk,
  page,
  id,
  drawing,
  change,
}: {
  readonly desk: Desk
  readonly page: number
  readonly id: string
  readonly drawing: Drawing
  readonly change: (draft: Draft) => void
}): ReactNode {
  const edit = (): void => {
    if (drawing.kind === 'stamp') {
      const { template: name, date, box } = drawing
      change({ id, template: name, date, box })
      return
    }
    desk.choosing('draw')
    desk.draw({ id, page, ...drawing.stroke, paths: drawing.paths })
  }
  return (
    <div>
      <span>{says(drawing)}</span>
      {canEdit(desk, drawing.kind) ? (
        <IconPress
          says={`Edit ${drawing.kind} ${id}`}
          icon="pen"
          off={drawing.kind === 'ink' && desk.pen.paths.length > 0}
          onPress={edit}
        />
      ) : null}
      {canEdit(desk, 'removeAnnotation') ? (
        <IconPress
          says={`Remove ${drawing.kind} ${id}`}
          icon="bin"
          onPress={() => {
            const { revision } = desk.host.view()
            send(desk, 'Remove a PDF mark', [{ edit: 'removeAnnotation', revision, id }])
          }}
        />
      ) : null}
    </div>
  )
}

export function StampTools({
  desk,
  page,
  show,
}: {
  readonly desk: Desk
  readonly page: number
  readonly show: (box: Area | undefined) => void
}): ReactNode {
  const [isOpen, open] = useState(false)
  const [draft, write] = useState<Draft>()
  const key = String(page)
  const { value: marks = [] } = usePart(desk.reads.marks, key, () => desk.reads.marks.read(key))
  if (desk.host.canDo?.('stamp') !== true) return null
  const change = (next: Draft | undefined): void => {
    write(next)
    show(next?.box)
  }
  return (
    <div className="pdf-image-placement">
      <button
        type="button"
        aria-expanded={isOpen}
        onClick={() => {
          open(!isOpen)
          change(undefined)
        }}
      >
        Drawings and stamps
      </button>
      {isOpen ? (
        <>
          {marks.map(({ id, drawing }) =>
            drawing === undefined ? null : (
              <DrawnRow key={id} desk={desk} page={page} id={id} drawing={drawing} change={change} />
            ),
          )}
          {draft === undefined && canEdit(desk, 'stamp') ? (
            <Press
              says="Add stamp"
              onPress={() => change(fresh(desk.sheets[page - 1] ?? { width: 612, height: 792 }))}
            />
          ) : null}
          {draft === undefined ? null : <StampForm desk={desk} page={page} value={draft} change={change} />}
        </>
      ) : null}
    </div>
  )
}
