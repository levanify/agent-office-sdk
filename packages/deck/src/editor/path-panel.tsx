import { setShapePath } from './raw-edits.ts'
import { useState, type ReactNode } from 'react'
import { Amount, Chosen, Part, Press, usePart, useRead } from '@office/draw/editor'
import type { Vertex } from '../model/path-contours.ts'
import { shapePath } from '../model/shape-path.ts'
import { shapesOn } from '../model/shapes.ts'
import type { Open } from './panel-fields.tsx'

export function InsertPolygon({ view }: Open): ReactNode {
  const off = usePart(
    view.followers,
    'state',
    () => !view.canEdit || !view.can('setShapePath') || view.choice.slides.length !== 1,
  )
  if (!view.page) return null
  function create() {
    const { width, height } = view.deck.size
    const vertices = [
      { x: width * 0.5, y: height * 0.3 },
      { x: width * 0.7, y: height * 0.7 },
      { x: width * 0.3, y: height * 0.7 },
    ]
    view.editNew([setShapePath({ operation: 'create', slide: view.choice.slide, vertices })], 'Insert polygon')
  }
  return (
    <Part title="Path">
      <Press says="Insert polygon" icon="plus" look="plain" off={off} onPress={create} />
    </Part>
  )
}
const operations = [
  ['Union', 'union'],
  ['Subtract', 'subtract'],
  ['Intersect', 'intersect'],
  ['Combine', 'combine'],
  ['Fragment', 'fragment'],
] as const
export function PathPanel({ view }: Open): ReactNode {
  const { shapes, canEdit, slide } = usePart(view.followers, 'state', () => view.look)
  const [other, choose] = useState('')
  const [contour, chooseContour] = useState(0)
  const [vertex, chooseVertex] = useState(0)
  const [first] = shapes,
    { page } = view
  const paths = useRead(view.host, ({ reader }) => {
    const visible = new Set<string>(page?.spots.map((s) => s.id))
    return shapesOn(page === undefined ? undefined : reader.tree(page.entry.path)).flatMap((s) => {
      if (!visible.has(s.id)) return []
      const path = shapePath(s)
      return path ? [{ id: s.id, name: s.name, path }] : []
    })
  })
  if (!first || !page || shapes.length > 8) return null
  const selected = paths.find((p) => p.id === first.id)
  if (!selected || shapes.some((s) => !paths.some((p) => s.id === p.id))) return null
  const { contours } = selected.path
  const ring = contours[contour] ? contour : 0
  const vertices = contours[ring]?.vertices ?? []
  const index = vertices[vertex] ? vertex : 0
  const point = vertices[index],
    next = vertices[(index + 1) % vertices.length]
  if (!point || !next) return null
  const off = !canEdit || !view.can('setShapePath')
  const count = contours.reduce((n, c) => n + c.vertices.length, 0)
  const choices = paths.filter((s) => s !== selected).map((s) => ({ value: slide + '/' + s.id, says: s.name }))
  const shape = slide + '/' + first.id
  const pair = choices.some((c) => c.value === other) ? other : ''
  const operands = shapes.length === 1 ? [shape, pair] : view.addresses
  const target = { shape, contour: ring, vertex: index }
  const change = (...args: [operation: 'remove'] | [operation: 'insert' | 'move', point: Vertex]): boolean =>
    view.edit(
      [
        setShapePath(
          args[0] === 'remove' ? { operation: args[0], ...target } : { operation: args[0], ...target, point: args[1] },
        ),
      ],
      'Edit a path vertex',
    )
  return (
    <>
      {choices.length > 0 ? (
        <Part title="Merge shapes">
          {shapes.length === 1 ? (
            <Chosen
              says="Other shape"
              value={pair}
              off={off}
              options={[{ value: '', says: 'Choose a shape' }, ...choices]}
              onChoose={choose}
            />
          ) : null}
          <p className="ao-quiet">
            Keep the style of {first.name}. Subtract cuts from this shape. Combine leaves odd overlaps filled.
          </p>
          <div className="ao-sides">
            {operations.map(([name, operation]) => (
              <Press
                key={name}
                says={name}
                look="plain"
                off={off || (shapes.length === 1 && pair === '')}
                onPress={() => {
                  if (view.edit([setShapePath({ operation, operands: [...operands] })], name + ' shapes')) {
                    choose('')
                    chooseContour(0)
                    chooseVertex(0)
                  }
                }}
              />
            ))}
          </div>
        </Part>
      ) : null}
      {shapes.length === 1 ? (
        <Part title="Edit points">
          <div className="ao-pair">
            <Chosen
              says="Contour"
              value={String(ring)}
              options={contours.map((c, i) => ({ value: String(i), says: (c.hole ? 'Hole ' : 'Outline ') + (i + 1) }))}
              onChoose={(value) => {
                chooseContour(Number(value))
                chooseVertex(0)
              }}
            />
            <Chosen
              says="Vertex number"
              value={String(index)}
              options={vertices.map(({ x, y }, i) => ({
                value: String(i),
                says: 'Point ' + (i + 1) + ' (' + x + ', ' + y + ')',
              }))}
              onChoose={(value) => {
                chooseVertex(Number(value))
              }}
            />
          </div>
          <div className="ao-pair">
            <Amount
              says="Vertex X"
              value={point.x}
              unit="pt"
              off={off}
              least={-100000}
              most={100000}
              onDone={(x) => {
                change('move', { ...point, x })
              }}
            />
            <Amount
              says="Vertex Y"
              value={point.y}
              unit="pt"
              off={off}
              least={-100000}
              most={100000}
              onDone={(y) => {
                change('move', { ...point, y })
              }}
            />
          </div>
          <div className="ao-sides">
            <Press
              says="Insert vertex"
              look="plain"
              off={off || count >= 256}
              onPress={() => {
                if (change('insert', { x: (point.x + next.x) / 2, y: (point.y + next.y) / 2 })) chooseVertex(index + 1)
              }}
            />
            <Press
              says="Remove vertex"
              look="plain"
              off={off || vertices.length <= 3}
              onPress={() => {
                if (change('remove')) chooseVertex(Math.max(0, index - 1))
              }}
            />
          </div>
        </Part>
      ) : null}
    </>
  )
}
