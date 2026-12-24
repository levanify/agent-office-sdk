import { IconPress, Press, usePart, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { Stamp, template, box as stampBox } from '../model/page-drawing.ts'
import { canEdit, send, type Desk } from './desk.ts'
import type { Area } from './page-reads.ts'

type Draft = Omit<Stamp, 'revision' | 'page'>
const fresh = (): Draft => ({
  template: 'RECEIVED',
  date: '',
  box: stampBox.parse({ x: 36, y: 36, width: 144, height: 54 }),
})

function StampForm({
  desk,
  page,
  show,
  close,
}: {
  readonly desk: Desk
  readonly page: number
  readonly show: (box: Area | undefined) => void
  readonly close: () => void
}): ReactNode {
  const [value, set] = useState(fresh)
  const ready = useRead(desk.host, (v) => v.connected && v.waiting === 0)
  const change = (next: Draft): void => {
    set(next)
    show(next.box)
  }
  const save = (): void => {
    const { revision } = desk.host.view()
    const parsed = Stamp.safeParse({ ...value, revision, page })
    if (!parsed.success) {
      desk.report('Enter a calendar date and a box of at least 48 by 18 points.')
      return
    }
    if (send(desk, 'Stamp a PDF', [{ edit: 'stamp', ...parsed.data }])) close()
  }
  return (
    <fieldset disabled={!ready}>
      <label>
        Stamp template{' '}
        <select
          value={value.template}
          onChange={(event) => change({ ...value, template: template.parse(event.currentTarget.value) })}
        >
          {template.options.map((name) => (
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
      <Press says="Cancel stamp" onPress={close} />
    </fieldset>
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
  const key = String(page)
  const { value: marks = [] } = usePart(desk.reads.marks, key, () => desk.reads.marks.read(key))
  if (!canEdit(desk, 'stamp')) return null
  const drawn = marks.filter(({ kind }) => kind === 'stamp' || kind === 'ink')
  return (
    <div className="pdf-image-placement">
      <button
        type="button"
        aria-expanded={isOpen}
        onClick={() => {
          open(!isOpen)
          show(isOpen ? undefined : fresh().box)
        }}
      >
        Stamps
      </button>
      {isOpen ? (
        <>
          {drawn.map(({ id, kind }) => (
            <div key={id}>
              <span>{kind === 'stamp' ? 'Stamp' : 'Drawing'}</span>
              <IconPress
                says={`Remove ${kind} ${id}`}
                icon="bin"
                onPress={() => {
                  const { revision } = desk.host.view()
                  send(desk, 'Remove a PDF mark', [{ edit: 'removeAnnotation', revision, id }])
                }}
              />
            </div>
          ))}
          <StampForm
            desk={desk}
            page={page}
            show={show}
            close={() => {
              open(false)
              show(undefined)
            }}
          />
        </>
      ) : null}
    </div>
  )
}
