import type { ReactNode } from 'react'
import { Amount, Colours, Part, Press, usePart } from '@office/draw/editor'
import { mixed } from '../model/colour.ts'
import type { GradientStop } from '../model/read-fill.ts'
import { maxGradientStops } from '../model/shape-gradient.ts'
import type { Open } from './panel-fields.tsx'
import { setShapeStyle } from './raw-edits.ts'
import { inkFor, useTheme } from './theme-ink.ts'

function between(stops: readonly GradientStop[]) {
  let best = -1
  let next = { action: 'add', at: 0.5, colour: { fixed: '#FFFFFF', opacity: 1 } }
  for (const [index, stop] of stops.entries()) {
    const before = stops[index - 1]
    if (before === undefined || stop.at - before.at <= best) continue
    best = stop.at - before.at
    next = {
      action: 'add',
      at: (stop.at + before.at) / 2,
      colour: { fixed: mixed(stop.colour, before.colour, 0.5), opacity: (stop.opacity + before.opacity) / 2 },
    }
  }
  return next
}
export function GradientPanel({ view }: Open): ReactNode {
  const off = usePart(view.followers, 'state', () => !view.canEdit || !view.can('setShapeStyle'))
  const facts = usePart(view.followers, 'state', () => view.facts.shape)
  const theme = useTheme(view)
  if (facts === undefined) return null
  const set = (look: Readonly<Record<string, unknown>>): void => {
    view.edit([setShapeStyle(view.addresses, look)], 'Gradient fill')
  }
  const edit = (gradientEdit: Readonly<Record<string, unknown>>): void => set({ gradientEdit })
  const gradient = facts.gradient
  if (gradient === undefined) {
    const colour = facts.fill === undefined || facts.fill === 'other' ? { theme: 'accent1' } : facts.fill
    return (
      <Part title="Gradient fill">
        <Press
          says={facts.fill === 'other' ? 'Replace with linear gradient' : 'Use linear gradient'}
          off={off}
          onPress={() =>
            set({
              fill: {
                angle: 0,
                stops: [
                  { at: 0, colour },
                  { at: 1, colour: { theme: 'light1' } },
                ],
              },
            })
          }
        />
      </Part>
    )
  }
  const { angle, stops } = gradient
  return (
    <Part title="Gradient fill">
      <Amount
        says="Gradient angle"
        value={angle}
        unit="°"
        least={0}
        most={360}
        off={off}
        onDone={(value) => edit({ action: 'angle', angle: value })}
      />
      <Press
        says="Add colour stop"
        off={off || stops.length >= maxGradientStops}
        onPress={() => edit(between(stops))}
      />
      {stops.map(({ colour, at, opacity }, index) => (
        <div key={index + '-' + at}>
          <div className="ao-row">
            <span>{colour}</span>
            <Colours
              says={'Stop ' + (index + 1) + ' colour'}
              value={colour}
              icon="fill"
              theme={theme.map((item) => item.colour)}
              off={off}
              onChoose={(value) => {
                if (value === null) return
                const ink = inkFor(theme, value)
                edit({
                  action: 'colour',
                  index,
                  colour: typeof ink === 'string' ? { fixed: ink, opacity } : { ...ink, opacity },
                })
              }}
            />
            <Press
              says={'Remove stop ' + (index + 1)}
              look="plain"
              off={off || stops.length <= 2}
              onPress={() => edit({ action: 'remove', index })}
            />
          </div>
          <div className="ao-pair">
            <Amount
              says={'Stop ' + (index + 1) + ' position'}
              unit="%"
              value={at * 100}
              least={0}
              most={100}
              off={off}
              onDone={(value) => edit({ action: 'move', index, at: value / 100 })}
            />
            <Amount
              says={'Stop ' + (index + 1) + ' opacity'}
              unit="%"
              value={opacity * 100}
              least={0}
              most={100}
              off={off}
              onDone={(value) => edit({ action: 'colour', index, colour: { fixed: colour, opacity: value / 100 } })}
            />
          </div>
        </div>
      ))}
    </Part>
  )
}
