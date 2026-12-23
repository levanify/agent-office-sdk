import { useState } from 'react'
import { isRefusal, type RecordSchedule, type ScheduleWindow } from '@office/core'
import { Press } from '@office/draw/editor'
import type { TableReader } from '../model/records.ts'
import { projectSchedule } from '../read/project-schedule.ts'
import type { ProjectionEditor } from './record-projection.ts'

type Item = RecordSchedule['entries'][number]
interface Proposal {
  readonly revision: number
  readonly plan: RecordSchedule
}
export function TaskPlan({
  config,
  entries,
  title,
  table,
  revision,
  write,
  planner,
  busy,
}: ProjectionEditor & {
  readonly config: ScheduleWindow
  readonly entries: readonly Item[]
  readonly title: (item: Item) => string
  readonly table: TableReader
  readonly busy: boolean
}) {
  const [editor, edit] = useState<number>()
  const [from, setFrom] = useState('')
  const [to, setTo] = useState('')
  const [lag, setLag] = useState('0')
  const [preview, setPreview] = useState<Proposal>()
  const [error, warn] = useState<string>()
  const { start, end } = config
  const plan = table.planning
  const freeze = planner('freezeBaseline'),
    save = planner('setDependencies')
  const fields = { table: table.definition.id, start, end }
  const locked = busy || editor !== undefined || preview !== undefined
  const links = plan?.links ?? []
  const byId = new Map(entries.map((item) => [item.id, item]))
  const names = (id: string) => {
    const item = byId.get(id)
    return item === undefined ? 'Outside range' : title(item)
  }
  function propose() {
    warn(undefined)
    const result = projectSchedule(table, { ...config, preview: true })
    if (isRefusal(result)) warn(result.message)
    else setPreview({ revision, plan: result })
  }
  function apply(proposal: Proposal) {
    const changes = proposal.plan.edits ?? []
    setPreview(undefined)
    if (proposal.revision !== revision) {
      warn('Refresh the schedule preview')
      return
    }
    if (write !== undefined && changes.length > 0) warn(write(changes, revision, 'Update successor dates'))
  }
  function add() {
    if (save === undefined || editor === undefined) return
    if (editor !== revision) {
      edit(undefined)
      warn('Refresh the schedule preview')
      return
    }
    const change = {
      edit: 'setDependencies',
      ...fields,
      links: [...links, { kind: 'finishToStart', from, to, lag: Number(lag) }],
    }
    const result = save([change], revision, 'Link tasks')
    warn(result)
    if (result === undefined) edit(undefined)
  }
  if (plan !== undefined && (plan.start !== start || plan.end !== end))
    return <small>Choose the linked date fields to inspect this task plan.</small>
  if (plan === undefined && save === undefined && freeze === undefined) return null
  const options = entries.map((item) => (
    <option key={item.id} value={item.id}>
      {title(item)}
    </option>
  ))
  return (
    <section className="ao-record-plan" aria-label="Task planning">
      <div className="ao-grid-tools">
        {plan?.baseline !== undefined ? (
          <strong title={plan.baseline.id}>Baseline frozen</strong>
        ) : freeze === undefined ? null : (
          <Press
            says="Freeze baseline"
            off={locked || entries.length === 0}
            onPress={() => warn(freeze([{ edit: 'freezeBaseline', ...fields }], revision, 'Freeze task baseline'))}
          />
        )}
        {save === undefined ? null : (
          <Press
            says="Add dependency"
            off={locked || entries.length < 2}
            onPress={() => {
              warn(undefined)
              edit(revision)
              setFrom(entries[0]?.id ?? '')
              setTo(entries[1]?.id ?? '')
              setLag('0')
            }}
          />
        )}
        {write === undefined || links.length === 0 ? null : (
          <Press says="Preview changes" off={locked} onPress={propose} />
        )}
        {links.length === 0 ? null : (
          <small>{entries.filter((item) => item.proposal !== undefined).length} pending task changes</small>
        )}
      </div>
      {editor === undefined ? null : (
        <div className="ao-grid-tools">
          <label>
            Predecessor{' '}
            <select
              className="ao-input"
              aria-label="Predecessor"
              value={from}
              onChange={(e) => setFrom(e.currentTarget.value)}
            >
              {options}
            </select>
          </label>
          <label>
            Successor{' '}
            <select
              className="ao-input"
              aria-label="Successor"
              value={to}
              onChange={(e) => setTo(e.currentTarget.value)}
            >
              {options}
            </select>
          </label>
          <label>
            Lag days{' '}
            <input
              type="number"
              min={0}
              value={lag}
              className="ao-input"
              onChange={(e) => setLag(e.currentTarget.value)}
            />
          </label>
          <Press says="Save link" off={busy || lag === ''} onPress={add} />
          <Press
            says="Cancel link"
            onPress={() => {
              edit(undefined)
              warn(undefined)
            }}
          />
        </div>
      )}
      {error === undefined ? null : <p role="alert">{error}</p>}
      {preview === undefined ? null : (
        <div className="ao-grid-tools">
          {preview.plan.entries.map((item) =>
            item.proposal === undefined ? null : (
              <span key={item.id}>
                {title(item)} → {item.proposal.start} – {item.proposal.end}
              </span>
            ),
          )}
          <Press
            says="Apply changes"
            look="main"
            off={busy || (preview.plan.edits?.length ?? 0) === 0}
            onPress={() => apply(preview)}
          />
          <Press says="Cancel preview" onPress={() => setPreview(undefined)} />
        </div>
      )}
      {links.length === 0 ? null : (
        <div className="ao-grid-tools">
          {links.map(({ from, to, lag }, index) => (
            <div key={from + '/' + to}>
              <span>
                {names(from)} → {names(to)} · {lag} {lag === 1 ? 'day' : 'days'}
              </span>
              {save === undefined ? null : (
                <Press
                  says={'Remove ' + names(from) + ' to ' + names(to)}
                  off={locked || !byId.has(from) || !byId.has(to)}
                  onPress={() =>
                    warn(
                      save(
                        [{ edit: 'setDependencies', ...fields, links: links.filter((_, i) => i !== index) }],
                        revision,
                        'Unlink tasks',
                      ),
                    )
                  }
                />
              )}
            </div>
          ))}
        </div>
      )}
    </section>
  )
}
