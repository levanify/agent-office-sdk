import type { ReactNode } from 'react'
import { Amount, Chosen, Part, Tick } from '../panel-fields.tsx'
import { setFinanceParts } from './chart-edits.ts'
import type { Charted } from './chart-panel.tsx'

export function FinancePart({ facts, chart, off, send }: Charted): ReactNode {
  const { finance, points, totals, growth, series } = facts, named = points.map((point, i) => ({ value: String(i + 1), says: point === '' ? `Bar ${i + 1}` : point }))
  if (finance === 'bridge') return <Part title="Bars that are totals"><p className="ao-quiet">Leave the start blank to work back from a later total. Leave other totals blank to add up the steps.</p><div>{named.map(({ value, says }) => <Tick key={value} says={says} on={totals.includes(Number(value))} off={off} onTurn={(on) => { send([setFinanceParts(chart, { totals: on ? [...totals, Number(value)].toSorted((a, b) => a - b) : totals.filter((t) => t !== Number(value)) })], 'Totals of a bridge') }} />)}</div></Part>
  if (finance !== 'growth' || growth === undefined) return null
  const set = (to: Readonly<Record<string, unknown>>): void => { send([setFinanceParts(chart, { growth: to })], 'Growth arrow') }
  return <Part title="Growth arrow">
    {series.length < 2 ? null : <Chosen says="Growth of" value={String(growth.series)} options={series.map((s, i) => ({ value: String(i + 1), says: s.name }))} off={off} onChoose={(value) => { set({ series: Number(value) }) }} />}
    <div className="ao-pair"><Chosen says="From" value={String(growth.from)} options={named} off={off} onChoose={(from) => { set({ series: growth.series, from: Number(from) }) }} /><Chosen says="To" value={String(growth.to)} options={named} off={off} onChoose={(to) => { set({ series: growth.series, to: Number(to) }) }} /></div>
    <Amount says="Years between them" value={growth.periods ?? Math.abs(growth.to - growth.from)} least={0.01} most={1000} off={off} onDone={(periods) => { set({ series: growth.series, periods }) }} />
  </Part>
}
