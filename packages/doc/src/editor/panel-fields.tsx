import { useId, useState, type KeyboardEvent, type ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import type { DocView } from './doc-view.ts'

export interface Open { readonly view: DocView }
export function Part({ title, children }: { readonly title: string; readonly children: ReactNode }): ReactNode { return <section className="ao-panel-part" aria-label={title}><h3 className="ao-panel-title">{title}</h3>{children}</section> }
export function Tick({ says, on, off, onTurn }: { readonly says: string; readonly on: boolean; readonly off?: boolean; readonly onTurn: (on: boolean) => void }): ReactNode {
  return <label className="ao-tick"><input type="checkbox" checked={on} disabled={off} onChange={(event) => { onTurn(event.currentTarget.checked) }} />{says}</label>
}
interface WrittenAs { readonly says: string; readonly value: string; readonly off?: boolean; readonly hint?: string; readonly unit?: string; readonly suggestions?: readonly string[]; readonly onDone: (text: string) => void }
export function Written({ says, value, off, hint, unit, suggestions, onDone }: WrittenAs): ReactNode {
  const list = useId(), keys = (event: KeyboardEvent<HTMLInputElement>): void => { if (event.key === 'Enter') { event.preventDefault(); event.currentTarget.blur() } else if (event.key === 'Escape') { event.stopPropagation(); event.currentTarget.value = value; event.currentTarget.blur() } }
  return <label className="ao-field">{says}<span className="ao-unit"><input key={value} className="ao-input" defaultValue={value} disabled={off} placeholder={hint} spellCheck={false} autoComplete="off" list={suggestions === undefined ? undefined : list} onKeyDown={keys} onBlur={(event) => { const text = event.currentTarget.value; if (text !== value) onDone(text) }} />{unit === undefined ? null : <i>{unit}</i>}</span>
    {suggestions === undefined ? null : <datalist id={list}>{suggestions.map((s) => <option key={s} value={s} />)}</datalist>}</label>
}
export const numberIn = (text: string): number | undefined => { const n = Number(text.trim().replace(',', '.')); return text.trim() === '' || !Number.isFinite(n) ? undefined : n }
export function Amount({ says, value, unit, off, least, most, onDone }: { readonly says: string; readonly value: number | undefined; readonly unit?: string; readonly off?: boolean; readonly least?: number; readonly most?: number; readonly onDone: (value: number) => void }): ReactNode {
  const [wrong, setWrong] = useState(0), shown = value === undefined ? '' : String(Math.round(value * 100) / 100)
  const done = (text: string): void => { const n = numberIn(text); if (n === undefined || n < (least ?? -Infinity) || n > (most ?? Infinity)) setWrong(wrong + 1); else onDone(n) }
  return <Written key={wrong} says={says} value={shown} {...(unit === undefined ? {} : { unit })} {...(off === undefined ? {} : { off })} onDone={done} />
}
export function Entry({ says, value, hint, onChange }: { readonly says: string; readonly value: string; readonly hint?: string; readonly onChange: (text: string) => void }): ReactNode {
  return <label className="ao-field">{says}<input className="ao-input" value={value} placeholder={hint} spellCheck={false} autoComplete="off" onChange={(event) => { onChange(event.currentTarget.value) }} /></label>
}
export interface Pick<Value extends string> { readonly value: Value; readonly says: string }
export function Chosen<Value extends string>({ says, value, options, off, onChoose }: { readonly says: string; readonly value: Value; readonly options: readonly Pick<Value>[]; readonly off?: boolean; readonly onChoose: (value: Value) => void }): ReactNode {
  return <label className="ao-field">{says}<select className="ao-choice ao-boxed" value={value} disabled={off} onChange={(event) => { const found = options.find((o) => o.value === event.currentTarget.value); if (found !== undefined) onChoose(found.value) }}>{options.map((o) => <option key={o.value} value={o.value}>{o.says}</option>)}</select></label>
}
export const withCapital = (text: string): string => text.slice(0, 1).toUpperCase() + text.slice(1)
export function Jump({ view, at, title, says, shown }: Open & { readonly at: string; readonly title: string; readonly says: string; readonly shown?: string }): ReactNode {
  return <button type="button" className="ao-jump" onClick={() => { view.goToPlace(at) }}><b>{withCapital(title)}</b><span>{says}</span>{shown === undefined ? null : <em>{shown}</em>}</button>
}
export function Empty({ children }: { readonly children: ReactNode }): ReactNode { return <p className="ao-empty">{children}</p> }
export function Writing({ says, button, initialText, off, rows, onSave }: { readonly says: string; readonly button: string; readonly initialText?: string; readonly off: boolean; readonly rows?: number; readonly onSave: (text: string) => boolean }): ReactNode {
  const [text, setText] = useState(initialText ?? ''), save = (): void => { if (text.trim() !== '' && onSave(text.trim())) setText(initialText === undefined ? '' : text.trim()) }
  return <div className="ao-writing"><textarea className="ao-input" rows={rows ?? 2} aria-label={says} placeholder={says} value={text} disabled={off} onChange={(event) => { setText(event.currentTarget.value) }} onKeyDown={(event) => { if (event.key === 'Enter' && (event.metaKey || event.ctrlKey)) { event.preventDefault(); save() } }} />
    {text.trim() === (initialText ?? '') ? null : <div className="ao-panel-buttons"><Press says={button} look="main" off={off} onPress={save} /></div>}</div>
}
