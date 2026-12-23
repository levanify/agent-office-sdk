import { useId, type ReactNode } from 'react'
import { isRefusal } from '@office/core'
import { timeline, type Timeline } from '@office/draw'
import { Chosen, Entry } from '@office/draw/editor'

interface Draft {
  readonly start: string
  readonly end: string
  readonly scale: Timeline['scale']
  readonly fiscal: string
  readonly locale: string
  readonly today: string
  readonly guides: string
  readonly anchors: string
  readonly tasks: string
}
export const initialCalendar = (): Draft => ({
  start: '2028-01-01',
  end: '2028-03-31',
  scale: 'month',
  fiscal: '',
  locale: '',
  today: '',
  guides: '',
  anchors: 'launch,2028-02-29',
  tasks:
    'Row,ID,Label,Shape,Start,End\nDesign,a,Prototype,bar,2028-01-02,2028-02-02\nDelivery,b,Build,arrow,2028-01-22,@launch\nDelivery,c,Launch,milestone,@launch,',
})
const fields = (line: string) => line.split(line.includes('\t') ? '\t' : ',').map((field) => field.trim())
const edge = (date: string) => (date.startsWith('@') ? { anchor: date.slice(1) } : date)

export function pastedTimeline(draft: Draft) {
  const { start, end, scale } = draft,
    locale = draft.locale.trim(),
    today = draft.today.trim()
  const [head, ...items] = draft.tasks.trimEnd().split(/\r?\n/).map(fields)
  if (head?.length !== 6 || head.some((s) => s === '') || items.length === 0 || items.length > 256)
    return 'Paste six headings followed by one to 256 activities.'
  const dates = draft.anchors.trim() === '' ? [] : draft.anchors.trim().split(/\r?\n/).map(fields)
  if (dates.some((entry) => entry.length !== 2)) return 'Give each named date a name and an ISO date.'
  const anchors = dates.map(([id, date]) => ({ id, date }))
  const guides = []
  for (const line of draft.guides.trim().split(/\r?\n/)) {
    if (line === '') continue
    const cells = fields(line),
      [id, kind, from = '', to = '', label] = cells
    if (kind === 'line' && cells.length === 3) guides.push({ id, kind, date: edge(from) })
    else if (kind === 'shade' && cells.length === 4) guides.push({ id, kind, start: edge(from), end: edge(to) })
    else if (kind === 'bracket' && cells.length === 5)
      guides.push({ id, kind, start: edge(from), end: edge(to), label })
    else return 'Use an ID, line, shade or bracket, the dates and a label for brackets.'
  }
  const groups = new Map<string, unknown[]>()
  for (const [i, cells] of items.entries()) {
    const [row = '', id, label, kind, from = '', to = ''] = cells
    if (row === '' || cells.length < 5 || cells.length > 6 || (kind === 'milestone' ? to !== '' : to === ''))
      return 'Check row ' + (i + 2) + '. Only milestones have a blank end date.'
    const group = groups.get(row) ?? []
    group.push(
      kind === 'milestone'
        ? { id, label, kind, date: edge(from) }
        : { id, label, kind, start: edge(from), end: edge(to) },
    )
    groups.set(row, group)
  }
  const rows = [...groups].map(([label, entries], i) => ({ label, id: 'row' + (i + 1), items: entries }))
  const fiscal =
    (scale === 'quarter' || scale === 'year') && draft.fiscal !== '' ? { fiscalStartMonth: Number(draft.fiscal) } : {}
  const plan = timeline({
    start,
    end,
    scale,
    rows,
    anchors,
    ...fiscal,
    ...(guides.length === 0 ? {} : { guides }),
    ...(locale === '' ? {} : { locale }),
    ...(today === '' ? {} : { today }),
  })
  return isRefusal(plan)
    ? plan.message
    : {
        source: plan.source,
        visible: plan.items.length,
        total: items.length,
        guides: plan.lines.length + plan.shades.length + plan.brackets.length,
      }
}

const months = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
] as const
interface Fields {
  readonly draft: Draft
  readonly change: (value: Draft) => void
  readonly preview: ReturnType<typeof pastedTimeline>
}
export function CalendarFields({ draft, change, preview }: Fields): ReactNode {
  const activities = useId(),
    dates = useId(),
    guides = useId()
  return (
    <>
      <div className="ao-pair">
        <Entry
          says="Window start"
          value={draft.start}
          onChange={(start) => {
            change({ ...draft, start })
          }}
        />
        <Entry
          says="Window end"
          value={draft.end}
          onChange={(end) => {
            change({ ...draft, end })
          }}
        />
      </div>
      <div className="ao-pair">
        <Chosen
          says="Calendar scale"
          value={draft.scale}
          options={[
            { value: 'day', says: 'Days' },
            { value: 'week', says: 'Weeks' },
            { value: 'month', says: 'Months' },
            { value: 'quarter', says: 'Quarters' },
            { value: 'year', says: 'Years' },
          ]}
          onChoose={(scale) => {
            change({ ...draft, scale })
          }}
        />
        <Entry
          says="Locale"
          value={draft.locale}
          hint="en"
          onChange={(locale) => {
            change({ ...draft, locale })
          }}
        />
      </div>
      {draft.scale === 'quarter' || draft.scale === 'year' ? (
        <div className="ao-pair">
          <Chosen
            says="Fiscal year starts"
            value={draft.fiscal}
            options={[
              { value: '', says: 'Use calendar year' },
              ...months.map((says, i) => ({ says, value: String(i + 1) })),
            ]}
            onChoose={(fiscal) => {
              change({ ...draft, fiscal })
            }}
          />
          <p className="ao-quiet">Fiscal years are named for the year they end.</p>
        </div>
      ) : null}
      <div className="ao-pair">
        <Entry
          says="Today"
          value={draft.today}
          hint="Optional YYYY-MM-DD"
          onChange={(today) => {
            change({ ...draft, today })
          }}
        />
        <div className="ao-stack">
          <label htmlFor={dates}>Named dates</label>
          <textarea
            className="ao-input"
            id={dates}
            rows={2}
            placeholder="launch,2028-02-29"
            spellCheck={false}
            value={draft.anchors}
            onChange={(event) => {
              change({ ...draft, anchors: event.currentTarget.value })
            }}
          />
        </div>
      </div>
      <p className="ao-quiet">
        Paste a row, ID, label, shape, start and end with headings. Use bar, arrow, chevron, pentagon or milestone.
        Enter dates as YYYY-MM-DD or @name. Leave the end blank for milestones.
      </p>
      <div className="ao-stack">
        <label htmlFor={activities}>Activities</label>
        <textarea
          className="ao-input"
          id={activities}
          rows={5}
          spellCheck={false}
          value={draft.tasks}
          onChange={(event) => {
            change({ ...draft, tasks: event.currentTarget.value })
          }}
        />
      </div>
      <div className="ao-stack">
        <label htmlFor={guides}>Calendar guides</label>
        <textarea
          className="ao-input"
          id={guides}
          rows={2}
          placeholder="m,line,@launch&#10;s,shade,2028-01-01,@launch&#10;p,bracket,2028-01-01,@launch,Build"
          spellCheck={false}
          value={draft.guides}
          onChange={(event) => {
            change({ ...draft, guides: event.currentTarget.value })
          }}
        />
      </div>
      {typeof preview === 'string' ? (
        <p role="alert">{preview}</p>
      ) : (
        <p role="status">
          {preview.visible} of {preview.total} activities and {preview.guides}{' '}
          {preview.guides === 1 ? 'guide' : 'guides'} in view. Full copies keep all activities.
        </p>
      )}
    </>
  )
}
