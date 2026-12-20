import { useState, type ReactNode } from 'react'
import { Chosen, Part, Tick, Written, numberIn } from '../panel-fields.tsx'
import { setAxis } from './chart-edits.ts'
import type { AxisFacts, AxisName } from './chart-facts.ts'
import type { Charted } from './chart-panel.tsx'

const titles: Readonly<Record<AxisName, string>> = { labels: 'Label axis', values: 'Number axis', second_values: 'Second number axis' }, dotTitles: Readonly<Record<AxisName, string>> = { labels: 'Axis across', values: 'Axis up', second_values: 'Second axis up' }
const units = [{ value: 'none', says: 'As they are' }, { value: '1000', says: 'Thousands' }, { value: '1000000', says: 'Millions' }, { value: '1000000000', says: 'Billions' }] as const
const places = [{ value: 'next', says: 'Beside the axis' }, { value: 'low', says: 'At the low end' }, { value: 'high', says: 'At the high end' }, { value: 'none', says: 'None' }] as const

export function AxisPart({ facts, chart, off, send, name, axis }: Charted & { readonly name: AxisName; readonly axis: AxisFacts }): ReactNode {
  const [invalid, retry] = useState(0)
  const set = (to: Readonly<Record<string, unknown>>, says: string): void => { send([setAxis(chart, name, to)], says) }
  const unit = String(axis.unit ?? 'none'), options = units.some((u) => u.value === unit) ? units : [...units, { value: unit, says: `Units of ${unit}` }]
  const base = (text: string): void => {
    if (text.trim() === '') { set({ unit: null, format: null }, 'Clear percentage base'); return }
    const target = numberIn(text)
    if (target === undefined || target <= 0) { retry(invalid + 1); return }
    set({ unit: target, unitShown: false, format: '0%', shown: true }, 'Set percentage base')
  }
  const limit = (says: string, key: 'least' | 'most' | 'every'): ReactNode => <Written says={says} value={axis[key] === undefined ? '' : String(axis[key])} hint="Automatic" off={off} onDone={(text) => { const n = numberIn(text); if (text.trim() === '' || n !== undefined) set({ [key]: n ?? null }, says) }} />
  return <Part title={(facts.grid.kind === 'dots' ? dotTitles : titles)[name]}>
    <Written says="Title" value={axis.title} hint="No title" off={off} onDone={(title) => { set({ title: title.trim() === '' ? null : title }, 'Title of an axis') }} />
    {axis.numbers ? <><div className="ao-thirds">{limit('Least', 'least')}{limit('Most', 'most')}{limit('Step', 'every')}</div><div className="ao-pair"><Written says="Number format" value={axis.format} hint="Automatic" off={off} onDone={(format) => { set({ format: format.trim() === '' ? null : format }, 'Number format of an axis') }} /><Chosen says="Show numbers in" value={unit} options={options} off={off} onChoose={(value) => { set(value === 'none' ? { unit: null } : { unit: Number(value), unitShown: true }, 'Unit of an axis') }} /></div></> : null}
    {name === 'values' && (facts.kind === 'stacked_column' || facts.kind === 'stacked_bar') ? <Written key={invalid} says="Base for 100%" value={String(facts.percentageBase ?? '')} hint="No fixed target" off={off} onDone={base} /> : null}
    <Chosen says="Labels stand" value={axis.labels} options={places} off={off} onChoose={(labels) => { set({ labels }, 'Labels of an axis') }} />
    <div><Tick says="Show this axis" on={axis.shown} off={off} onTurn={(shown) => { set({ shown }, 'Show an axis') }} /><Tick says="Grid lines" on={axis.grid} off={off} onTurn={(on) => { set({ gridlines: on ? 'quiet' : 'none' }, 'Grid lines') }} />{axis.numbers ? <Tick says="Log scale" on={axis.log} off={off} onTurn={(on) => { set({ log: on ? 10 : null }, 'Log scale') }} /> : null}<Tick says="The other way round" on={axis.backwards} off={off} onTurn={(backwards) => { set({ backwards }, 'Turn an axis round') }} /></div>
  </Part>
}
