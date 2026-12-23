import type { ReactNode } from 'react'
import { Colours } from '../colours.tsx'
import { Part } from '../panel-fields.tsx'
import { setChartStyle } from './chart-edits.ts'
import { chartInkFor, shownInk } from './chart-ink.ts'
import type { Charted } from './chart-panel.tsx'

export function StockPart({ facts, chart, off, theme, send }: Charted): ReactNode {
  const { stock } = facts
  if (stock === undefined) return null
  return (
    <Part title="Prices">
      {stock.map(({ says, colour }, at) => (
        <div key={says} className="ao-row">
          <span>{says}</span>
          <Colours
            says={says}
            icon="fill"
            value={shownInk(theme, colour)}
            off={off}
            theme={theme.map((t) => t.colour)}
            onChoose={(chosen) => {
              if (chosen === null) return
              const colours = stock.map((one, i) => (i === at ? chartInkFor(theme, chosen) : one.colour))
              send([setChartStyle(chart, { colours })], says)
            }}
          />
        </div>
      ))}
    </Part>
  )
}
