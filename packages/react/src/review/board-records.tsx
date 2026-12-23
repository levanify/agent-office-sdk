import { useState, type ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import type { BoardAt, FrameReply, TableFieldReply } from '@office/core'
import type { Calls } from '../connection/calls.ts'
import { useWork } from '../hooks/use-work.ts'
import { Wrong } from '../controls/loads.tsx'
import { LocalCalendar, LinkedCalendar, type ChangeCalendar } from './board-schedules.tsx'
import { BoardCards } from './board-cards.tsx'

type Binding = NonNullable<FrameReply['binding']>
interface Props extends BoardAt {
  readonly calls: Calls
  readonly calendar: FrameReply['calendar']
  readonly schedule: ChangeCalendar | undefined
  readonly binding: Binding | undefined
  readonly bind: ((value: Binding | null) => void) | undefined
}
interface Table {
  readonly id: string
  readonly label: string
  readonly fields: readonly TableFieldReply[]
}
export function BoardRecords({ calls, binding, bind, id, frame, revision, calendar, schedule }: Props): ReactNode {
  const [open, toggle] = useState<'cards' | 'local' | 'records'>()
  const close = () => toggle(undefined)
  const boardAt = { id, frame, revision }
  if (open === 'cards' && bind)
    return (
      <Attach
        calls={calls}
        close={close}
        render={(current, source) => (
          <Columns
            key={current.id}
            table={current}
            attach={(values) => bind({ source, table: current.id, ...values })}
          />
        )}
      />
    )
  if (open === 'records' && schedule)
    return (
      <Attach
        calls={calls}
        close={close}
        render={(current, source) => (
          <Dates
            key={current.id}
            fields={current.fields}
            attach={(start, end) => schedule({ kind: 'records', source, table: current.id, start, end })}
          />
        )}
      />
    )
  return (
    <>
      {open === undefined && ((bind && !binding) || (schedule && !calendar)) ? (
        <div className="ao-board-fields">
          {bind && !binding ? <Press says="Link records" onPress={() => toggle('cards')} /> : null}
          {schedule && !calendar ? (
            <>
              <Press says="New schedule" onPress={() => toggle('local')} />
              <Press says="Link schedule" onPress={() => toggle('records')} />
            </>
          ) : null}
        </div>
      ) : null}
      {binding ? <BoardCards boardAt={boardAt} calls={calls} binding={binding} bind={bind} /> : null}
      {calendar?.kind === 'records' ? (
        <LinkedCalendar boardAt={boardAt} calls={calls} calendar={calendar} change={schedule} />
      ) : calendar || open === 'local' ? (
        <LocalCalendar calendar={calendar} change={schedule} cancel={close} />
      ) : null}
    </>
  )
}
function Dates({
  fields,
  attach,
}: {
  readonly fields: Table['fields']
  readonly attach: (start: string, end: string) => void
}): ReactNode {
  const [start, first] = useState(''),
    [end, last] = useState('')
  const select = (label: string, value: string, choose: (id: string) => void) => (
    <label>
      {label}
      <select aria-label={label} className="ao-input" value={value} onChange={(e) => choose(e.currentTarget.value)}>
        <option value="">Choose a date</option>
        {fields
          .filter((f) => f.kind === 'date')
          .map((f) => (
            <option value={f.id} key={f.id}>
              {f.label}
            </option>
          ))}
      </select>
    </label>
  )
  return (
    <div className="ao-board-fields">
      {select('Start field', start, first)}
      {select('Finish field', end, last)}
      <Press
        says="Attach schedule"
        off={start === '' || end === '' || start === end}
        onPress={() => attach(start, end)}
      />
    </div>
  )
}
interface Setup {
  readonly calls: Calls
  readonly render: (table: Table, source: string) => ReactNode
  readonly close: () => void
}
function Attach({ calls, render, close }: Setup): ReactNode {
  const [file, select] = useState('')
  const [tables, load] = useState<Table[]>()
  const [table, choose] = useState('')
  const work = useWork()
  const current = tables?.find((item) => item.id === table) ?? tables?.[0]
  const open = () =>
    work.run(async () => {
      load(undefined)
      choose('')
      const collection: Table[] = []
      let after: string | undefined
      do {
        const reply = await calls.act('fetch', { id: file.trim(), what: 'object', after, limit: 500 })
        for (const item of reply.objects ?? [])
          if (item.fields) collection.push({ id: item.id, label: item.text ?? item.id, fields: item.fields })
        after = reply.next
      } while (after !== undefined)
      load(collection)
    })
  return (
    <section className="ao-board-linked" aria-label="Link records">
      <div className="ao-board-fields">
        <label>
          Records file ID
          <input
            className="ao-input"
            value={file}
            disabled={work.busy}
            onChange={(e) => {
              select(e.currentTarget.value)
              load(undefined)
            }}
          />
        </label>
        <Press says="Load tables" onPress={open} off={file.trim() === '' || work.busy} />
        {current ? (
          <label>
            Table
            <select
              aria-label="Records table"
              className="ao-input"
              value={current.id}
              onChange={(e) => choose(e.currentTarget.value)}
            >
              {tables?.map((t) => (
                <option value={t.id} key={t.id}>
                  {t.label}
                </option>
              ))}
            </select>
          </label>
        ) : null}
        <Press says="Cancel" onPress={close} />
      </div>
      {tables?.length === 0 ? <p role="alert">Choose a Records file with a table.</p> : null}
      {work.failure ? <Wrong failure={work.failure} /> : null}
      {current ? render(current, file.trim()) : null}
    </section>
  )
}
function Columns({
  table,
  attach,
}: {
  readonly table: Table
  readonly attach: (values: Pick<Binding, 'fields' | 'group' | 'order' | 'measure'>) => void
}): ReactNode {
  const [group, setGroup] = useState(''),
    [order, setOrder] = useState(''),
    [measure, setMeasure] = useState('')
  const [fields, setFields] = useState<string[]>([])
  const selector = (name: string, kind: string, value: string, change: (s: string) => void) => (
    <label>
      {name}
      <select aria-label={name} className="ao-input" value={value} onChange={(e) => change(e.currentTarget.value)}>
        <option value="">{kind === 'duration' ? 'None' : 'Choose a field'}</option>
        {table.fields
          .filter((f) => f.kind === kind && !f.multiple)
          .map((f) => (
            <option key={f.id} value={f.id}>
              {f.label}
            </option>
          ))}
      </select>
    </label>
  )
  return (
    <div className="ao-board-fields">
      {selector('Card status', 'choice', group, setGroup)}
      {selector('Card rank', 'decimal', order, setOrder)}
      {selector('Total time', 'duration', measure, setMeasure)}
      {table.fields.map((f) => (
        <label key={f.id}>
          <input
            type="checkbox"
            aria-label={'Display ' + f.label}
            checked={fields.includes(f.id)}
            disabled={!fields.includes(f.id) && fields.length >= 64}
            onChange={(e) =>
              setFields(e.currentTarget.checked ? [...fields, f.id] : fields.filter((id) => id !== f.id))
            }
          />
          {f.label}
        </label>
      ))}
      <Press
        says="Attach table"
        off={fields.length === 0 || order === '' || group === ''}
        onPress={() => attach({ group, order, fields, measure: measure === '' ? null : measure })}
      />
    </div>
  )
}
