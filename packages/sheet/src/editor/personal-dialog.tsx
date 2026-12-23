import { isRefusal, type FilterAsk, type FilterView } from '@office/core'
import { Chosen, Entry, Press, Question, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { privateRows } from '../calculator/filtering.ts'
import { columnLetters, writeBox } from '../model/address.ts'
import { areaIn, boxIn } from '../model/boxes.ts'
import { dataBox } from './command-edits.ts'
import { typedLimits } from './filter-limits.ts'
import type { Open } from './panel-fields.tsx'
import type { PersonalFilter } from './personal-filters.ts'

import { AccountFilters } from './account-filters.tsx'
const comparisons = [
  { value: 'exact', says: 'Is exactly' },
  { value: 'notEqual', says: 'Does not equal' },
  { value: 'greaterThan', says: 'Greater than' },
  { value: 'lessThan', says: 'Less than' },
  { value: 'greaterThanOrEqual', says: 'At least' },
  { value: 'lessThanOrEqual', says: 'At most' },
] as const
type Comparison = (typeof comparisons)[number]['value']
export function PersonalDialog({ view }: Open): ReactNode {
  const [box] = useState(() => dataBox(view)),
    [column, setColumn] = useState(columnLetters(box.fromColumn))
  const [name, setName] = useState(''),
    [value, setValue] = useState(''),
    [message, setMessage] = useState('')
  const { personal } = view
  const [saved, setSaved] = useState(() => personal.choices(view.sheet))
  const [compare, setCompare] = useState<Comparison>('exact')
  const [more, setMore] = useState<FilterAsk[]>([])
  const criterion: FilterAsk = {
    column: column.trim(),
    ...(compare === 'exact' ? { values: [value] } : { conditions: [{ is: compare, value }] }),
  }
  const typed = [...more, criterion]
  const current: FilterView = useRead(view.host, () => ({
    name: name.trim() === '' ? 'My view' : name.trim(),
    columns: typed.map((ask) =>
      ask.conditions === undefined ? ask : { ...ask, conditions: typedLimits(view, box, ask.column, ask.conditions) },
    ),
  }))
  const rows = useRead(view.host, () =>
    privateRows(view.book, view.book.sheet(view.sheet.id) ?? view.sheet, box, current),
  )
  const close = (): void => {
    view.openDialog(undefined)
  }
  const activate = (choice: PersonalFilter): void => {
    const sheet = view.book.sheet(view.sheet.id) ?? view.sheet,
      region = boxIn(sheet, choice.area)
    if (region === undefined) {
      setMessage('The selected range has moved or been deleted')
      return
    }
    const matches = privateRows(view.book, sheet, region, choice.view)
    if (isRefusal(matches)) {
      setMessage(matches.message)
      return
    }
    view.applyView(choice)
  }
  const apply = (save: boolean): void => {
    const area = areaIn(view.sheet, box)
    if (area === undefined) return
    const choice = { area, view: current }
    if (save && !personal.store(view.sheet, current.name, choice)) {
      setMessage('Could not save this view in the tab. Try applying it without saving')
      return
    }
    activate(choice)
  }
  const remove = (key: string): void => {
    if (!personal.store(view.sheet, key)) {
      setMessage('Could not remove the saved view')
      return
    }
    setSaved(personal.choices(view.sheet))
    if (personal.active(view.sheet)?.view.name === key) view.applyView(undefined)
  }
  const off = value === '' || isRefusal(rows)
  return (
    <Question
      title="Personal filters"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          <Press
            says="Apply once"
            look="plain"
            off={off}
            onPress={() => {
              apply(false)
            }}
          />
          <Press
            says="Save and apply"
            look="main"
            off={off || name.trim() === '' || saved.some((f) => f.view.name === current.name)}
            onPress={() => {
              apply(true)
            }}
          />
        </>
      }
    >
      <p>{writeBox(box)} · The first row contains headings. Save and apply keeps a view in this tab.</p>
      <Entry says="View name" value={name} onChange={setName} />
      {more.map((item, i) => (
        <div key={item.column + ' ' + i} className="ao-pair">
          <span>
            {item.column} · {comparisons.find((option) => option.value === (item.conditions?.[0]?.is ?? 'exact'))?.says}{' '}
            {item.values?.[0] ?? item.conditions?.[0]?.value}
          </span>
          <Press
            says={'Remove condition ' + (i + 1)}
            onPress={() => {
              setMore(more.filter((_, index) => index !== i))
            }}
          />
        </div>
      ))}
      <div className="ao-level">
        <Entry says="Column letter or heading" value={column} onChange={setColumn} />
        <Chosen says="Comparison" options={comparisons} value={compare} onChoose={setCompare} />
        <Entry says="Show this value" value={value} onChange={setValue} />
      </div>
      <Press
        says="Add another condition"
        look="plain"
        off={off || more.length >= 63}
        onPress={() => {
          setMore(typed)
          setColumn('')
          setValue('')
          setCompare('exact')
        }}
      />
      <p role="status">
        {message !== ''
          ? message
          : isRefusal(rows)
            ? rows.message
            : value === ''
              ? 'Enter a value to see matches'
              : rows.length + ' matching rows'}
      </p>
      <AccountFilters
        view={view}
        box={box}
        proposed={off || name.trim() === '' ? undefined : current}
        activate={activate}
      />
      {saved.map((f) => (
        <div className="ao-pair" key={f.view.name}>
          <Press
            says={'Apply ' + f.view.name}
            onPress={() => {
              activate(f)
            }}
          />
          <Press
            says={'Forget ' + f.view.name}
            look="plain"
            onPress={() => {
              remove(f.view.name)
            }}
          />
        </div>
      ))}
    </Question>
  )
}
