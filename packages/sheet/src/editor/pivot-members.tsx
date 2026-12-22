import { useState, type ReactNode } from 'react'
import { lower } from '@office/draw'
import { Chosen, Press, Tick, useRead } from '@office/draw/editor'
import { readSpot } from '../model/address.ts'
import { shownValue } from '../model/cell.ts'
import type { Table } from '../model/sheet-parts.ts'
import { tableBox } from '../model/table-area.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { Open } from './panel-fields.tsx'

type Member = string | number | boolean | null
const key = (member: Member) => JSON.stringify(typeof member === 'string' ? lower(member) : member)
export function optionsIn(
  book: WorkbookReader,
  table: Table,
  field: string,
  selected: readonly Member[],
): readonly Member[] {
  const column = table.columns.find((c) => c.name === field)?.column
  if (column === undefined) return []
  const rangeSheet = readSpot(table.name)?.sheet
  const source =
    rangeSheet !== undefined
      ? book.sheetNamed(rangeSheet)
      : book.sheets.find((s) => s.parts.tables.some((t) => t.id === table.id))
  if (source === undefined) return []
  const data = tableBox(source, table)
  if (data === undefined) return []
  const all = new Map(selected.map((item) => [key(item), item]))
  for (let i = data.firstData; i <= data.lastData; i++) {
    const row = source.rows.keyAt(i)
    if (row === undefined) continue
    const member = shownValue(source.cell(row, column))
    if (typeof member === 'object' && member !== null) continue
    const id = key(member)
    if (!all.has(id)) all.set(id, member)
  }
  return [...all.values()]
}

export interface MemberFilter {
  readonly field: string
  readonly members: readonly Member[]
}
export function incompleteFilter({ field, members }: MemberFilter): boolean {
  return field !== '' && (members.length === 0 || members.length > 1000)
}
interface Selection extends Open {
  readonly table: Table
  readonly selection: MemberFilter
  readonly retained?: readonly Member[]
  readonly onChange: (next: MemberFilter) => void
}

function Members({ view, table, selection, retained = [], onChange }: Selection): ReactNode {
  const [start, setStart] = useState(0)
  const { field, members } = selection
  const options = useRead(view.host, ({ reader }) => optionsIn(reader, table, field, retained))
  const selected = new Set(members.map(key)),
    size = 10
  return (
    <>
      <p>
        {members.length} selected out of {options.length}. Select 1 to 1,000 members.
      </p>
      {options.slice(start, start + size).map((member) => (
        <Tick
          key={key(member)}
          says={member === null ? '(blank)' : JSON.stringify(member)}
          on={selected.has(key(member))}
          off={members.length >= 1000 && !selected.has(key(member))}
          onTurn={(on) =>
            onChange({ field, members: on ? [...members, member] : members.filter((v) => key(v) !== key(member)) })
          }
        />
      ))}
      {start === 0 ? null : <Press says="Previous members" onPress={() => setStart(start - size)} />}
      {start + size >= options.length ? null : <Press says="Next members" onPress={() => setStart(start + size)} />}
    </>
  )
}
export function PivotMembers(props: Selection): ReactNode {
  const { table, selection, onChange } = props
  const fields = [{ value: '', says: 'All' }, ...table.columns.map((c) => ({ value: c.name, says: c.name }))]
  return (
    <>
      <Chosen
        says="Filter field"
        options={fields}
        value={selection.field}
        onChoose={(field) => onChange({ field, members: [] })}
      />
      {selection.field === '' ? null : <Members key={selection.field} {...props} />}
    </>
  )
}
