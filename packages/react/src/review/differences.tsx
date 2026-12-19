import { useState, type ReactNode } from 'react'
import type { Comparison } from '../connection/papers.ts'
import { ValueOf } from './change-value.tsx'

interface Shown { readonly of: Comparison; readonly onGoTo: (place: string) => void }
export function Differences({ of: { differences, more, total }, onGoTo }: Shown): ReactNode {
  const [shown, setShown] = useState(500), visible = differences.slice(0, shown)
  if (differences.length === 0 && !more) return <p className="ao-empty">Nothing that you can see is different</p>
  return <>
    {more || differences.length > shown ? <p role="status">{visible.length} shown, {differences.length} loaded{total === undefined ? '' : ` of ${total}`}</p> : null}
    <ul className="ao-differences">{visible.map((d) => <li key={`${d.category ?? ''} ${d.location ?? d.place}`}><button type="button" onClick={() => { onGoTo(d.place) }}>{d.place}</button><div className="ao-before"><ValueOf cell={d.before} text={d.textBefore} /></div><div className="ao-after"><ValueOf cell={d.after} text={d.textAfter} />{d.detail === undefined ? null : <small>{d.detail}</small>}</div></li>)}</ul>
    {more || differences.length > shown ? <button type="button" disabled={differences.length <= shown} onClick={() => { setShown(shown + 500) }}>Show more changes</button> : null}
  </>
}
