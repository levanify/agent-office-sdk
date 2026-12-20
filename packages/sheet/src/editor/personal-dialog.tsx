import { isRefusal } from '@office/core'
import { Entry, Press, Question, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { privateRows } from '../calculator/filtering.ts'
import { columnLetters, writeBox } from '../model/address.ts'
import { areaIn, boxIn } from '../model/boxes.ts'
import { dataBox } from './command-edits.ts'
import type { Open } from './panel-fields.tsx'
import type { PersonalFilter } from './personal-filters.ts'

export function PersonalDialog({ view }: Open): ReactNode {
  const [box] = useState(() => dataBox(view)), [column, setColumn] = useState(columnLetters(box.fromColumn))
  const [name, setName] = useState(''), [value, setValue] = useState(''), [message, setMessage] = useState('')
  const { personal } = view
  const [saved, setSaved] = useState(() => personal.choices(view.sheet))
  const current = { name: name.trim() === '' ? 'My view' : name.trim(), columns: [{ column: column.trim(), values: [value] }] }
  const rows = useRead(view.host, () => privateRows(view.book, view.book.sheet(view.sheet.id) ?? view.sheet, box, current))
  const close = (): void => { view.openDialog(undefined) }
  const activate = (choice: PersonalFilter): void => {
    const sheet = view.book.sheet(view.sheet.id) ?? view.sheet, region = boxIn(sheet, choice.area)
    if (region === undefined) { setMessage('The selected range has moved or been deleted'); return }
    const matches = privateRows(view.book, sheet, region, choice.view)
    if (isRefusal(matches)) { setMessage(matches.message); return }
    view.applyView(choice)
  }
  const apply = (save: boolean): void => {
    const area = areaIn(view.sheet, box)
    if (area === undefined) return
    const choice = { area, view: current }
    if (save && !personal.store(view.sheet, current.name, choice)) { setMessage('Could not save this view in the tab. Try applying it without saving'); return }
    activate(choice)
  }
  const remove = (key: string): void => {
    if (!personal.store(view.sheet, key)) { setMessage('Could not remove the saved view'); return }
    setSaved(personal.choices(view.sheet))
    if (personal.active(view.sheet)?.view.name === key) view.applyView(undefined)
  }
  const off = value === '' || isRefusal(rows)
  return <Question title="Personal filters" onLeave={close} buttons={<>
    <Press says="Cancel" look="plain" onPress={close} />
    <Press says="Apply once" off={off} onPress={() => { apply(false) }} />
    <Press says="Save and apply" look="main" off={off || name.trim() === '' || saved.some((f) => f.view.name === current.name)} onPress={() => { apply(true) }} />
  </>}>
    <p>{writeBox(box)} · The first row contains headings. Saved views stay in this tab for your account.</p>
    <Entry says="View name" value={name} onChange={setName} />
    <div className="ao-pair">
      <Entry says="Column letter or heading" value={column} onChange={setColumn} />
      <Entry says="Show this value" value={value} onChange={setValue} />
    </div>
    <p role="status">{message !== '' ? message : (isRefusal(rows) ? rows.message : value === '' ? 'Enter a value to see matches' : rows.length + ' matching rows')}</p>
    {saved.map((f) => <div className="ao-pair" key={f.view.name}>
      <Press says={'Apply ' + f.view.name} onPress={() => { activate(f) }} />
      <Press says={'Forget ' + f.view.name} look="plain" onPress={() => { remove(f.view.name) }} />
    </div>)}
  </Question>
}
