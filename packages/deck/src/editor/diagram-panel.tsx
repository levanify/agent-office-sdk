import { setDiagram, type DiagramChange } from './raw-edits.ts'
import { useId, type ReactNode } from 'react'
import { Chosen, IconPress, Part, Press, usePart, Written } from '@office/draw/editor'
import type { Open } from './panel-fields.tsx'

export function InsertDiagram({ view }: Open): ReactNode {
  const off = usePart(
    view.followers,
    'state',
    () => !view.canEdit || !view.can('setDiagram') || view.choice.slides.length !== 1,
  )
  if (view.page === undefined) return null
  function create() {
    const { width, height } = view.deck.size
    const position = { x: width * 0.1, y: height * 0.15, width: width * 0.8, height: height * 0.7 }
    const nodes = [
      { id: 1, parent: null, text: 'Team' },
      { id: 2, parent: 1, text: 'Operations' },
      { id: 3, parent: 1, text: 'Sales' },
    ]
    view.editNew(
      [setDiagram({ action: 'create', slide: view.choice.slide, position, layout: 'down', nodes })],
      'Insert hierarchy',
    )
  }
  return (
    <Part title="Diagram">
      <Press says="Insert hierarchy" icon="plus" look="plain" off={off} onPress={create} />
    </Part>
  )
}
function freeNumber(nodes: readonly { readonly id: number }[]): number {
  const used = new Set(nodes.map((node) => node.id))
  let free = 1
  while (used.has(free)) free++
  return free
}
export function DiagramPanel({ view }: Open): ReactNode {
  const tree = usePart(view.followers, 'state', () => view.facts.shape?.diagram)
  const off = usePart(view.followers, 'state', () => !view.canEdit || !view.can('setDiagram'))
  const prefix = useId()
  const [diagram] = view.addresses
  if (!tree || diagram === undefined) return null
  const { nodes } = tree
  const change = (what: DiagramChange, says: string): void => {
    view.edit([setDiagram({ diagram, ...what })], says)
  }
  const next = freeNumber(nodes)
  const add = (parent: number | null) =>
    change({ action: 'add', item: { id: next, parent, text: 'Item ' + next } }, 'Add a diagram item')
  const full = nodes.length >= 128
  return (
    <>
      <Part title="Hierarchy">
        <Chosen
          says="Hierarchy direction"
          off={off}
          value={tree.layout}
          options={[
            { value: 'down', says: 'Top to bottom' },
            { value: 'right', says: 'Left to right' },
          ]}
          onChoose={(layout) => {
            change({ action: 'layout', layout }, 'Change diagram layout')
          }}
        />
        <Press
          says="Add root"
          icon="plus"
          off={off || full}
          onPress={() => {
            add(null)
          }}
        />
      </Part>
      {nodes.map(({ id, text, parent }) => {
        const siblings = nodes.filter((node) => node.parent === parent)
        const index = siblings.findIndex((node) => node.id === id)
        const subtree = new Set([id])
        for (const node of nodes) if (node.parent !== null && subtree.has(node.parent)) subtree.add(node.id)
        const move = (parent: number | null, index: number) =>
          change({ action: 'move', id, parent, index }, 'Move a diagram item')
        const item = 'Item ' + id
        return (
          <Part key={id} title={item}>
            <Written
              says={item + ' label'}
              value={text}
              off={off}
              onDone={(text) => {
                change({ action: 'rename', id, text }, 'Edit a diagram label')
              }}
            />
            <div className="ao-field">
              <label htmlFor={prefix + id}>{item} parent</label>
              <select
                id={prefix + id}
                className="ao-choice ao-boxed"
                disabled={off}
                value={parent ?? ''}
                onChange={(event) => {
                  const value = event.currentTarget.value
                  const newParent = value === '' ? null : Number(value)
                  move(newParent, nodes.filter((node) => node.parent === newParent && node.id !== id).length)
                }}
              >
                <option value="">Top level</option>
                {nodes
                  .filter((row) => !subtree.has(row.id))
                  .map((row) => (
                    <option value={row.id} key={row.id}>
                      {row.id} · {row.text}
                    </option>
                  ))}
              </select>
            </div>
            <div className="ao-row">
              <IconPress
                says={'Move item ' + id + ' up'}
                icon="up"
                off={off || index === 0}
                onPress={() => {
                  move(parent, index - 1)
                }}
              />
              <IconPress
                says={'Move item ' + id + ' down'}
                icon="down"
                off={off || index === siblings.length - 1}
                onPress={() => {
                  move(parent, index + 1)
                }}
              />
              <IconPress
                says={'Promote item ' + id}
                icon="outdent"
                off={off || parent === null}
                onPress={() => {
                  change({ action: 'promote', id }, 'Promote a diagram item')
                }}
              />
              <IconPress
                says={'Demote item ' + id}
                icon="indent"
                off={off || index === 0}
                onPress={() => {
                  change({ action: 'demote', id }, 'Demote a diagram item')
                }}
              />
              <IconPress
                says={'Add child to item ' + id}
                icon="plus"
                off={off || full}
                onPress={() => {
                  add(id)
                }}
              />
              <IconPress
                says={'Remove item ' + id}
                icon="minus"
                off={off || subtree.size === nodes.length}
                onPress={() => {
                  change({ action: 'remove', id }, 'Remove a diagram branch')
                }}
              />
            </div>
            {subtree.size > 1 ? (
              <p className="ao-quiet">Removing this item also removes {subtree.size - 1} below it.</p>
            ) : null}
          </Part>
        )
      })}
    </>
  )
}
