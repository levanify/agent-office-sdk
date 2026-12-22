import { useState, type ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import type { BoardAt, FrameReply, TableFieldReply } from '@office/core'
import type { Calls } from '../connection/calls.ts'
import { useWork } from '../hooks/use-work.ts'
import { Wrong } from '../controls/loads.tsx'
import { BoardCards } from './board-cards.tsx'

type Binding = NonNullable<FrameReply['binding']>
interface Props extends BoardAt {
  readonly calls: Calls
  readonly binding: Binding | undefined
  readonly bind: ((value: Binding | null) => void) | undefined
}
interface Table {
  readonly id: string
  readonly label: string
  readonly fields: readonly TableFieldReply[]
}
export function BoardRecords({ calls, binding, bind, id, frame, revision }: Props): ReactNode {
  const [open, toggle] = useState(false)
  if (binding) return <BoardCards boardAt={{ id, frame, revision }} calls={calls} binding={binding} bind={bind} />
  if (!bind) return null
  if (!open)
    return (
      <div className="ao-board-fields">
        <Press says="Link records" onPress={() => toggle(true)} />
      </div>
    )
  return <Attach calls={calls} bind={bind} close={() => toggle(false)} />
}
interface Setup {
  readonly calls: Calls
  readonly bind: (value: Binding) => void
  readonly close: () => void
}
function Attach({ calls, bind, close }: Setup): ReactNode {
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
      {current ? (
        <Columns
          key={current.id}
          table={current}
          attach={(values) => bind({ source: file.trim(), table: current.id, ...values })}
        />
      ) : null}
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
