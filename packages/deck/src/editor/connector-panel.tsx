import { useId, type ReactNode } from 'react'
import { Part, usePart, useRead } from '@office/draw/editor'
import { anchorOf } from '../model/address.ts'
import { connectionSites, endpoints } from '../model/connector-ports.ts'
import { shapesOn } from '../model/shapes.ts'
import type { Open } from './panel-fields.tsx'

export function ConnectorPanel({ view }: Open): ReactNode {
  const {
    shapes: [first],
    canEdit,
  } = usePart(view.followers, 'state', () => view.look)
  const prefix = useId()
  const { page } = view
  const shapes = useRead(view.host, ({ reader }) =>
    shapesOn(page === undefined ? undefined : reader.tree(page.entry.path)),
  )
  if (first === undefined || page === undefined) return null
  const line = shapes.find((shape) => shape.id === first.id)
  if (line === undefined) return null
  const ends = endpoints(page.entry, shapes, line.shown, first.position)
  const positions = new Map(page.spots.map((spot) => [spot.id, spot.position]))
  const choices = shapes.flatMap((shape) => {
    const position = positions.get(shape.id)
    if (position === undefined) return []
    const target = anchorOf({ slide: page.entry, shape })
    return connectionSites(shape, position).map(({ index, x, y }) => ({
      value: target + '@' + index,
      says:
        (shape.name === '' ? shape.id : shape.name) +
        ' · site ' +
        index +
        ' (' +
        Math.round(x) +
        ', ' +
        Math.round(y) +
        ')',
      port: { target, site: index },
    }))
  })
  const disabled = !canEdit || !view.can('setPosition') || first.still || !first.sizes
  return (
    <Part title="Connections">
      {(['start', 'end'] as const).map((name) => {
        const point = ends[name],
          id = prefix + name
        const value = 'target' in point ? point.target + '@' + point.site : ''
        return (
          <div key={name} className="ao-field">
            <label htmlFor={id}>{name === 'start' ? 'Start connection' : 'End connection'}</label>
            <select
              id={id}
              className="ao-choice ao-boxed"
              value={value}
              disabled={disabled}
              onChange={(event) => {
                const chosen = event.currentTarget.value
                const port = chosen === '' ? null : choices.find((item) => item.value === chosen)?.port
                if (port !== undefined)
                  view.edit(
                    [{ edit: 'setPosition', shapes: view.addresses, connectorPorts: { [name]: port } }],
                    'Connect line',
                  )
              }}
            >
              <option value="">Unattached</option>
              {value !== '' && !choices.some((choice) => choice.value === value) ? (
                <option value={value} disabled>
                  Existing connection
                </option>
              ) : null}
              {choices.map((choice) => (
                <option key={choice.value} value={choice.value}>
                  {choice.says}
                </option>
              ))}
            </select>
          </div>
        )
      })}
    </Part>
  )
}
