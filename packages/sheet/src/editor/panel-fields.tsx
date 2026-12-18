import { useId, type KeyboardEvent, type ReactNode } from 'react'
import { usePart, useRead } from '@office/draw/editor'
import { columnLetters, quotedSheet } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import type { SheetView } from './sheet-view.ts'
import { oneCell, type Spot } from './states/choosing.ts'

export interface Open { readonly view: SheetView }
export function Part({ title, children }: { readonly title: string; readonly children: ReactNode }): ReactNode { return <section className="ao-panel-part" aria-label={title}><h3 className="ao-panel-title">{title}</h3>{children}</section> }
export function Tick({ says, on, off, onTurn }: { readonly says: string; readonly on: boolean; readonly off?: boolean; readonly onTurn: (on: boolean) => void }): ReactNode {
  return <label className="ao-tick"><input type="checkbox" checked={on} disabled={off} onChange={(event) => { onTurn(event.currentTarget.checked) }} />{says}</label>
}
interface Written { readonly says: string; readonly value: string; readonly off?: boolean; readonly kind?: 'text' | 'number'; readonly hint?: string; readonly suggestions?: readonly string[]; readonly onDone: (text: string) => void }
export function Written({ says, value, off, kind, hint, suggestions, onDone }: Written): ReactNode {
  const list = useId(), keys = (event: KeyboardEvent<HTMLInputElement>): void => { if (event.key === 'Enter') { event.preventDefault(); event.currentTarget.blur() } else if (event.key === 'Escape') { event.stopPropagation(); event.currentTarget.value = value; event.currentTarget.blur() } }
  return <label className="ao-field">{says}<input key={value} className="ao-input" type={kind ?? 'text'} defaultValue={value} disabled={off} placeholder={hint} spellCheck={false} autoComplete="off" list={suggestions === undefined ? undefined : list} onKeyDown={keys} onBlur={(event) => { const text = event.currentTarget.value; if (text !== value) onDone(text) }} />
    {suggestions === undefined ? null : <datalist id={list}>{suggestions.map((s) => <option key={s} value={s} />)}</datalist>}</label>
}
export function Entry({ says, value, hint, kind, onChange }: { readonly says: string; readonly value: string; readonly hint?: string; readonly kind?: 'text' | 'number'; readonly onChange: (text: string) => void }): ReactNode {
  return <label className="ao-field">{says}<input className="ao-input" type={kind ?? 'text'} value={value} placeholder={hint} spellCheck={false} autoComplete="off" onChange={(event) => { onChange(event.currentTarget.value) }} /></label>
}
export function Chosen<Value extends string>({ says, value, options, off, onChoose }: { readonly says: string; readonly value: Value; readonly options: readonly { readonly value: Value; readonly says: string }[]; readonly off?: boolean; readonly onChoose: (value: Value) => void }): ReactNode {
  return <label className="ao-field">{says}<select className="ao-choice ao-boxed" value={value} disabled={off} onChange={(event) => { const found = options.find((o) => o.value === event.currentTarget.value); if (found !== undefined) onChoose(found.value) }}>{options.map((o) => <option key={o.value} value={o.value}>{o.says}</option>)}</select></label>
}
export function Jump({ view, sheet, at, says, shown, here }: Open & { readonly sheet: SheetId; readonly at: Spot; readonly says: string; readonly shown?: string; readonly here?: string | undefined }): ReactNode {
  const on = useRead(view.host, () => { const { id, name } = view.sheetOf(sheet); return { id, name } }), shownNow = usePart(view.followers, 'state', () => view.sheet.id), address = here ?? `${on.id === shownNow ? '' : `${quotedSheet(on.name)}!`}${columnLetters(at.column)}${at.row}`
  return <button type="button" className="ao-jump" onClick={() => { view.goTo(sheet, oneCell(at).picks[0]) }}><b>{address}</b><span>{says}</span>{shown === undefined ? null : <em>{shown}</em>}</button>
}
export function Empty({ children }: { readonly children: ReactNode }): ReactNode { return <p className="ao-empty">{children}</p> }
