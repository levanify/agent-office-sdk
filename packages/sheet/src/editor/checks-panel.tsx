import { useState, type ReactNode } from 'react'
import { Press, usePart, usePartOfFile, useRead } from '@office/draw/editor'
import { quotedSheet, writeBox } from '../model/address.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { Chosen, Empty, Jump, Part, type Open } from './panel-fields.tsx'
import { findingKinds, findingsIn, type Finding, type FindingKind } from './sheet-checks.ts'
import { slowly, type Slow } from './slowly.ts'

const titles: Readonly<Record<FindingKind, string>> = { error: 'Errors', old: 'Results that are not current', differs: 'Formulas unlike their neighbours', typedNumber: 'Numbers typed in formulas' }
const most = 100
function* everySheet(book: WorkbookReader, sheets: readonly SheetReader[]): Slow<readonly Finding[]> {
  const found: Finding[] = []
  for (const sheet of sheets) found.push(...yield* findingsIn(book, sheet))
  return found
}
interface Run extends Finding { readonly to: number; readonly here: string | undefined }
export function runsOf(list: readonly Finding[]): readonly Run[] {
  const runs: Run[] = []
  for (const f of list) {
    const last = runs.at(-1), joins = last?.sheet === f.sheet && last.says === f.says && last.at.row === f.at.row && last.to + 1 === f.at.column
    if (joins) runs[runs.length - 1] = { ...last, to: f.at.column, here: writeBox({ fromRow: f.at.row, toRow: f.at.row, fromColumn: last.at.column, toColumn: f.at.column }) }
    else runs.push({ ...f, to: f.at.column, here: undefined })
  }
  return runs
}
export function ChecksPanel({ view }: Open): ReactNode {
  const version = usePartOfFile(view.host, (v) => v.version), [where, setWhere] = useState<'sheet' | 'book'>('sheet'), [done, setDone] = useState<{ readonly list: readonly Finding[]; readonly version: number; readonly says: string }>(), sheets = useRead(view.host, ({ reader }) => reader.sheets.map(({ id, name }) => ({ id, name }))), here = usePart(view.followers, 'state', () => view.sheet.id), hereName = sheets.find((s) => s.id === here)?.name ?? ''
  const check = (): void => { const { book, sheet: { name } } = view; slowly(view.lifetime, everySheet(book, where === 'sheet' ? [view.sheet] : book.sheets.filter((s) => s.visibility === 'visible')), (list) => { setDone({ list, version, says: where === 'sheet' ? name : 'every sheet' }) }) }
  return <>
    <div className="ao-panel-part"><Chosen says="Where" value={where} options={[{ value: 'sheet', says: 'This sheet' }, { value: 'book', says: 'Every sheet' }]} onChoose={setWhere} /><Press says={done === undefined ? `Check ${where === 'sheet' ? hereName : 'every sheet'}` : 'Check again'} look="main" onPress={check} />{done !== undefined && done.version !== version ? <p className="ao-quiet">The file has changed since</p> : null}</div>
    {done === undefined ? <Empty>Finds errors, results that are not current, formulas that differ from the ones beside them, and numbers typed in formulas</Empty> : done.list.length === 0 ? <Empty>Nothing found on {done.says}</Empty> : findingKinds.map((kind) => {
      const list = done.list.filter((f) => f.kind === kind)
      return list.length === 0 ? null : <Part key={kind} title={`${titles[kind]} (${new Intl.NumberFormat('en').format(list.length)})`}><div className="ao-list">{runsOf(list).slice(0, most).map((f) => { const on = sheets.find((s) => s.id === f.sheet); return on === undefined ? null : <Jump key={`${f.sheet} ${f.at.row} ${f.at.column}`} view={view} sheet={on.id} at={f.at} says={f.says} here={f.here === undefined ? undefined : `${on.id === here ? '' : `${quotedSheet(on.name)}!`}${f.here}`} /> })}</div>{runsOf(list).length > most ? <p className="ao-quiet">These are the first {most}</p> : null}</Part>
    })}
  </>
}
