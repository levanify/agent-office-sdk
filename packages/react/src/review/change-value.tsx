import type { ReactNode } from 'react'
import type { Difference } from '../connection/papers.ts'

type Cell = NonNullable<Difference['before']>
const words: Readonly<Record<string, string>> = { may_be_old: 'may be old', out_of_date: 'out of date', missing: 'missing' }
export function ValueOf({ cell, text }: { readonly cell: Cell | undefined; readonly text?: string | undefined }): ReactNode {
  if (cell === undefined) return text === undefined || text === '' ? <span className="ao-none">Nothing</span> : <span className="ao-value"><b>{text}</b></span>
  const note = words[cell.state], shown = cell.error ?? cell.shown ?? cell.value ?? cell.lastKnown
  return <span className="ao-value"><b>{shown === null || shown === undefined || shown === '' ? 'Empty' : String(shown)}</b>{cell.formula === undefined ? null : <code>{cell.formula}</code>}{note === undefined ? null : <small>{note}</small>}</span>
}
