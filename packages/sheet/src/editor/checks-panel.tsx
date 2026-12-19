import { useState, type ReactNode } from 'react'
import { Chosen, Empty, Part, Press, usePart, usePartOfFile, useRead } from '@office/draw/editor'
import { quotedSheet, writeBox } from '../model/address.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { Jump, type Open } from './panel-fields.tsx'
import { confirmResults } from './raw-edits.ts'
import { findingKinds, findingsIn, runsOf, type Finding, type FindingKind, type Run } from './sheet-checks.ts'
import { slowly, type Slow } from './slowly.ts'

const titles: Readonly<Record<FindingKind, string>> = { error: 'Errors', old: 'Results that are not current', differs: 'Formulas unlike their neighbours', typedNumber: 'Numbers typed in formulas' }
const most = 100
function* everySheet(book: WorkbookReader, sheets: readonly SheetReader[]): Slow<readonly Finding[]> {
  const found: Finding[] = []
  for (const sheet of sheets) for (const one of yield* findingsIn(book, sheet)) found.push(one)
  return found
}
const cellsOf = ({ name }: Pick<SheetReader, 'name'>, { at, to }: Pick<Run, 'at' | 'to'>, last = at.row): string => `${quotedSheet(name)}!${writeBox({ fromRow: at.row, toRow: last, fromColumn: at.column, toColumn: to })}`
export function ChecksPanel({ view }: Open): ReactNode {
  const version = usePartOfFile(view.host, (v) => v.version), [where, setWhere] = useState<'sheet' | 'book'>('sheet'), [done, setDone] = useState<{ readonly list: readonly Finding[]; readonly version: number; readonly says: string }>(), sheets = useRead(view.host, ({ reader }) => reader.sheets.map(({ id, name }) => ({ id, name }))), here = usePart(view.followers, 'state', () => view.sheet.id), hereName = sheets.find((s) => s.id === here)?.name ?? '', off = !usePart(view.followers, 'state', () => view.canEdit)
  const check = (): void => { const { book, sheet: { name } } = view; slowly(view.lifetime, everySheet(book, where === 'sheet' ? [view.sheet] : book.sheets.filter((s) => s.visibility === 'visible')), (list) => { setDone({ list, version, says: where === 'sheet' ? name : 'every sheet' }) }) }
  const stillHold = (ranges: readonly string[], isSaid: (f: Finding) => boolean): void => {
    if (done !== undefined && view.edit(ranges.map((range) => confirmResults(range)), ranges.length === 1 && ranges[0] !== undefined ? `Say that ${ranges[0]} still holds` : 'Say that old numbers still hold')) setDone({ ...done, list: done.list.filter((f) => f.mayHold !== true || !isSaid(f)) })
  }
  const allHold = (list: readonly Finding[]): void => {
    const on = new Set(list.filter((f) => f.mayHold).map((f) => f.sheet))
    stillHold(view.book.sheets.filter((s) => on.has(s.id)).map((s) => cellsOf(s, { at: { row: 1, column: 1 }, to: s.used.columns }, s.used.rows)), () => true)
  }
  return <>
    <div className="ao-panel-part"><Chosen says="Where" value={where} options={[{ value: 'sheet', says: 'This sheet' }, { value: 'book', says: 'Every sheet' }]} onChoose={setWhere} /><Press says={done === undefined ? `Check ${where === 'sheet' ? hereName : 'every sheet'}` : 'Check again'} look="main" onPress={check} />{done !== undefined && done.version !== version ? <p className="ao-quiet">The file has changed since</p> : null}</div>
    {done === undefined ? <Empty>Finds errors, results that are not current, formulas that differ from the ones beside them, and numbers typed in formulas</Empty> : done.list.length === 0 ? <Empty>Nothing found on {done.says}</Empty> : findingKinds.map((kind) => {
      const list = done.list.filter((f) => f.kind === kind)
      return list.length === 0 ? null : <Part key={kind} title={`${titles[kind]} (${new Intl.NumberFormat('en').format(list.length)})`}>{kind === 'old' && list.some((f) => f.mayHold) ? <div className="ao-sides"><p className="ao-quiet">Only Excel can work some of these out. If they still hold, say so. They then count as saved numbers, with your name and the day</p><Press says="All of them still hold" look="plain" off={off} onPress={() => { allHold(list) }} /></div> : null}<div className="ao-list">{runsOf(list).slice(0, most).map((f) => { const on = sheets.find((s) => s.id === f.sheet); return on === undefined ? null : <div key={`${f.sheet} ${f.at.row} ${f.at.column}`} className="ao-row"><Jump view={view} sheet={on.id} at={f.at} says={f.says} here={f.here === undefined ? undefined : `${on.id === here ? '' : `${quotedSheet(on.name)}!`}${f.here}`} />{f.mayHold ? <Press says="Still holds" off={off} onPress={() => { stillHold([cellsOf(on, f)], (one) => one.sheet === f.sheet && one.at.row === f.at.row && one.at.column >= f.at.column && one.at.column <= f.to) }} /> : null}</div> })}</div>{runsOf(list).length > most ? <p className="ao-quiet">These are the first {most}</p> : null}</Part>
    })}
  </>
}
