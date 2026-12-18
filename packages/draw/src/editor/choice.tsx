import type { ReactNode } from 'react'

export interface Option<Value extends string> { readonly value: Value; readonly says: string }
export function Choice<Value extends string>({ says, value, options, off = false, width, onChoose }: { readonly says: string; readonly value: Value | undefined; readonly options: readonly Option<Value>[]; readonly off?: boolean; readonly width?: number; readonly onChoose: (value: Value) => void }): ReactNode {
  const choose = (text: string): void => { const chosen = options.find((o) => o.value === text); if (chosen !== undefined) onChoose(chosen.value) }
  return <select className="ao-choice" title={says} aria-label={says} disabled={off} style={{ width }} value={value ?? ''} onChange={(event) => { choose(event.currentTarget.value) }}>
    {value === undefined ? <option value="" /> : null}
    {options.map((o) => <option key={o.value} value={o.value}>{o.says}</option>)}
  </select>
}
export function Labelled({ says, children }: { readonly says: string; readonly children: ReactNode }): ReactNode { return <label className="ao-field">{says}{children}</label> }
export function Said({ kind, children }: { readonly kind?: 'good' | 'warn' | 'bad'; readonly children: ReactNode }): ReactNode { return <span className="ao-said" data-kind={kind}>{children}</span> }
