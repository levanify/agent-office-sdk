import type { ReactNode } from 'react'
import { Colours } from '../colours.tsx'
import { chartInkFor, dashes, shownInk } from './chart-ink.ts'
import { Amount, Chosen, Part, Tick } from '../panel-fields.tsx'
import { setFinanceParts, setSeries } from './chart-edits.ts'
import type { Charted } from './chart-panel.tsx'

export function FinancePart({ facts, chart, off, send, theme }: Charted): ReactNode {
  const { finance, points, totals, growth, series } = facts,
    named = points.map((point, i) => ({ value: String(i + 1), says: point === '' ? `Bar ${i + 1}` : point }))
  if (finance === 'bridge') {
    const { connectors } = facts,
      style = (look: Readonly<Record<string, unknown>>): void => {
        send([setFinanceParts(chart, { connectors: look })], 'Bridge connectors')
      }
    return (
      <>
        <Part title="Bars that are totals">
          <p className="ao-quiet">
            Leave the start blank to work back from a later total. Leave other totals blank to add up the steps.
          </p>
          <div>
            {named.map(({ value, says }) => (
              <Tick
                key={value}
                says={says}
                on={totals.includes(Number(value))}
                off={off}
                onTurn={(on) => {
                  send(
                    [
                      setFinanceParts(chart, {
                        totals: on
                          ? [...totals, Number(value)].toSorted((a, b) => a - b)
                          : totals.filter((t) => t !== Number(value)),
                      }),
                    ],
                    'Totals of a bridge',
                  )
                }}
              />
            ))}
          </div>
        </Part>
        {connectors === undefined ? null : (
          <Part title="Bridge connectors">
            <div className="ao-row">
              <span>Colour</span>
              <Colours
                says="Connector colour"
                icon="fill"
                value={shownInk(theme, connectors.ink)}
                off={off}
                theme={theme.map((t) => t.colour)}
                onChoose={(colour) => {
                  if (colour !== null) style({ colour: chartInkFor(theme, colour) })
                }}
              />
            </div>
            <div className="ao-pair">
              <Amount
                says="Connector width"
                unit="pt"
                value={connectors.width}
                least={0}
                most={1584}
                off={off}
                onDone={(width) => {
                  style({ width })
                }}
              />
              <Chosen
                says="Connector line"
                value={connectors.dash}
                options={connectors.dash === 'mixed' ? [{ value: 'mixed', says: 'Mixed' }, ...dashes] : dashes}
                off={off}
                onChoose={(dash) => {
                  if (dash !== 'mixed') style({ dash })
                }}
              />
            </div>
          </Part>
        )}
      </>
    )
  }
  if (facts.gauge !== undefined)
    return (
      <Part title="Colours of the gauge">
        {facts.gauge.map((one) => (
          <div key={`${one.series} ${one.point}`} className="ao-row">
            <span>{one.name}</span>
            <Colours
              says={`Colour of ${one.name}`}
              icon="fill"
              value={shownInk(theme, one.ink)}
              off={off}
              theme={theme.map((t) => t.colour)}
              onChoose={(colour) => {
                if (colour !== null)
                  send(
                    [
                      setSeries(chart, one.series, {
                        points: [{ point: one.point, colour: chartInkFor(theme, colour) }],
                      }),
                    ],
                    'Colour of a gauge',
                  )
              }}
            />
          </div>
        ))}
      </Part>
    )
  if (finance !== 'growth' || growth === undefined) return null
  const set = (to: Readonly<Record<string, unknown>>): void => {
    send([setFinanceParts(chart, { growth: to })], 'Growth arrow')
  }
  return (
    <Part title="Growth arrow">
      {series.length < 2 ? null : (
        <Chosen
          says="Growth of"
          value={String(growth.series)}
          options={series.map((s, i) => ({ value: String(i + 1), says: s.name }))}
          off={off}
          onChoose={(value) => {
            set({ series: Number(value) })
          }}
        />
      )}
      <div className="ao-pair">
        <Chosen
          says="From"
          value={String(growth.from)}
          options={named}
          off={off}
          onChoose={(from) => {
            set({ series: growth.series, from: Number(from) })
          }}
        />
        <Chosen
          says="To"
          value={String(growth.to)}
          options={named}
          off={off}
          onChoose={(to) => {
            set({ series: growth.series, to: Number(to) })
          }}
        />
      </div>
      <Amount
        says="Years between them"
        value={growth.periods ?? Math.abs(growth.to - growth.from)}
        least={0.01}
        most={1000}
        off={off}
        onDone={(periods) => {
          set({ series: growth.series, periods })
        }}
      />
    </Part>
  )
}
