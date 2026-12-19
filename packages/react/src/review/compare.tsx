import type { ReactNode } from 'react'
import { IconPress, Panel } from '@office/draw/editor'
import { Loads } from '../controls/loads.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { Differences } from './differences.tsx'

interface Compared { readonly id: string; readonly from: number; readonly to: number; readonly title: string; readonly onGoTo: (place: string) => void; readonly onBack: () => void; readonly onClose: () => void }
export function Compare({ id, from, to, title, onGoTo, onBack, onClose }: Compared): ReactNode {
  const { papers } = useConnection(), source = papers.comparison.of(`${id} ${from} ${to}`)
  return <Panel title="What changed" onClose={onClose}>
    <div className="ao-panel-part ao-compare-head"><IconPress says="Back to the history" icon="left" onPress={onBack} /><span>{title}</span></div>
    <Loads from={source} says="Comparing">{(of) => <Differences key={`${id} ${from} ${to}`} of={of} onGoTo={onGoTo} />}</Loads>
  </Panel>
}
