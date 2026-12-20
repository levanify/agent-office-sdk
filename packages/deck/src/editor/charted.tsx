import type { ReactNode } from 'react'
import { ChartPanel, Empty, Press, usePart } from '@office/draw/editor'
import type { Open } from './panel-fields.tsx'
import { useTheme } from './theme-ink.ts'

export function Charted({ view }: Open): ReactNode {
  const picked = usePart(view.followers, 'state', () => view.choice.mark)
  const facts = usePart(view.followers, 'state', () => view.facts.chart), off = !usePart(view.followers, 'state', () => view.canEdit), chart = usePart(view.followers, 'state', () => view.addresses[0]), theme = useTheme(view)
  if (facts === undefined || chart === undefined) return <Empty>Click a chart to change it</Empty>
  return <ChartPanel picked={picked} facts={facts} chart={chart} off={off} theme={theme} send={(edits, says) => view.edit(edits, says)} source={<div className="ao-sides"><Press says="Take them from a spreadsheet" look="plain" off={off} onPress={() => { view.openDialog('fileLink') }} /></div>} />
}
