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
              const ink = chartInkFor(theme, chosen),
                before = stock.slice(0, at).map((one) => one.colour)
              if (at === 0 || JSON.stringify(ink) !== JSON.stringify(colour))
                send([setChartStyle(chart, { colours: [...before, ink] })], says)
            }}
          />
        </div>
      ))}
    </Part>
  )
}
