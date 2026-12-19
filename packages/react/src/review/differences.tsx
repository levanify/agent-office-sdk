import type { ReactNode } from 'react'
import type { Comparison } from '../connection/papers.ts'
import { ValueOf } from './change-value.tsx'

interface Shown { readonly of: Comparison; readonly onGoTo: (place: string) => void }
export function Differences({ of: { differences, more }, onGoTo }: Shown): ReactNode {
  if (differences.length === 0) return <p className="ao-empty">Nothing that you can see is different</p>
  return <>
    <ul className="ao-differences">{differences.map((d) => <li key={d.place}><button type="button" onClick={() => { onGoTo(d.place) }}>{d.place}</button><div className="ao-before"><ValueOf cell={d.before} text={d.textBefore} /></div><div className="ao-after"><ValueOf cell={d.after} text={d.textAfter} /></div></li>)}</ul>
    {more ? <p className="ao-hint">There are more. These are the first {differences.length}</p> : null}
  </>
}
