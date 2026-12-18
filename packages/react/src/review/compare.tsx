import type { ReactNode } from 'react'
import { IconPress, Panel } from '@office/draw/editor'
import { Loads } from '../controls/loads.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { ValueOf } from './change-value.tsx'

interface Compared { readonly id: string; readonly from: number; readonly to: number | undefined; readonly title: string; readonly onGoTo: (place: string) => void; readonly onBack: () => void; readonly onClose: () => void }
export function Compare({ id, from, to, title, onGoTo, onBack, onClose }: Compared): ReactNode {
  const { papers } = useConnection(), source = papers.comparison.of(`${id} ${from}${to === undefined ? '' : ` ${to}`}`)
  return <Panel title="What changed" onClose={onClose}>
    <div className="ao-panel-part ao-compare-head"><IconPress says="Back to the history" icon="left" onPress={onBack} /><span>{title}</span></div>
    <Loads from={source} says="Comparing">{({ differences, more }) => differences.length === 0 ? <p className="ao-empty">Nothing that you can see is different</p> : <>
      <ul className="ao-differences">{differences.map((d) => <li key={d.place}><button type="button" onClick={() => { onGoTo(d.place) }}>{d.place}</button><div className="ao-before"><ValueOf cell={d.before} text={d.textBefore} /></div><div className="ao-after"><ValueOf cell={d.after} text={d.textAfter} /></div></li>)}</ul>
      {more ? <p className="ao-hint">There are more. These are the first {differences.length}</p> : null}
    </>}</Loads>
  </Panel>
}
