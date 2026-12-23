import { readBlockId } from '../model/ids.ts'
import type { DiagramTree } from '@office/draw'
import { Press, usePart } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { roomAt } from '../model/measures.ts'
import { close } from './dialog-buttons.tsx'
import { addAndSelectPicture } from './new-drawing.ts'
import { Chosen, Part, Writing, type Open } from './panel-fields.tsx'
import { changeDiagram } from './raw-edits.ts'

export function InsertHierarchy({ view }: Open): ReactNode {
  const off = usePart(view.followers, 'state', () => !view.canEdit || !view.can('diagram'))
  function create() {
    const at = view.over.from.block,
      room = roomAt(view.doc, readBlockId(at) ?? null)
    const insert = changeDiagram(at, {
      action: 'create',
      width: Math.min(360, room.width),
      height: Math.min(200, room.height),
      layout: 'down',
      nodes: [{ id: 1, parent: null, text: 'Team' }],
    })
    close(view)
    addAndSelectPicture(view, insert, 'Word hierarchy', 'Add hierarchy')
  }
  return <Press says="Add hierarchy" icon="plus" look="plain" off={off} onPress={create} />
}
type Node = DiagramTree['nodes'][number]
const label = (n: Node) => ({ value: String(n.id), says: String(n.id) + ' · ' + n.text })
const layouts = [
  { value: 'down', says: 'Top to bottom' },
  { value: 'right', says: 'Left to right' },
] as const
function freeNumber(nodes: readonly Node[]): number {
  let free = 1
  while (nodes.some((n) => n.id === free)) free++
  return free
}
export function HierarchyPanel({
  view,
  picture,
  tree,
  off,
}: Open & { readonly picture: string; readonly tree: DiagramTree; readonly off: boolean }): ReactNode {
  const { nodes, layout } = tree
  const [selected, select] = useState('')
  const node = nodes.find((n) => String(n.id) === selected) ?? nodes[0]
  if (!node) return null
  const { id, parent } = node
  const siblings = nodes.filter((n) => n.parent === parent)
  const slot = siblings.indexOf(node)
  const subtree = new Set([id])
  for (const n of nodes) if (n.parent !== null && subtree.has(n.parent)) subtree.add(n.id)
  const parents = [{ value: '', says: 'Top level' }, ...nodes.filter((n) => !subtree.has(n.id)).map(label)]
  const send = (change: Parameters<typeof changeDiagram>[1], says: string) =>
    view.edit([changeDiagram(picture, change)], says)
  const insert = (owner: number | null) => {
    const next = freeNumber(nodes)
    if (send({ action: 'add', item: { id: next, parent: owner, text: 'Item ' + String(next) } }, 'Add node'))
      select(String(next))
  }
  return (
    <Part title="Hierarchy">
      <Chosen
        says="Hierarchy layout"
        value={layout}
        options={layouts}
        off={off}
        onChoose={(layout) => {
          send({ action: 'layout', layout }, 'Change orientation')
        }}
      />
      <Chosen says="Hierarchy node" value={String(id)} options={nodes.map(label)} onChoose={select} />
      <Writing
        key={JSON.stringify([id, node.text])}
        says="Node label"
        initialText={node.text}
        button="Rename node"
        off={off}
        onSave={(text) => send({ action: 'rename', id, text }, 'Rename node')}
      />
      <Chosen
        says="Parent node"
        value={parent === null ? '' : String(parent)}
        options={parents}
        off={off}
        onChoose={(value) => {
          const parent = value === '' ? null : Number(value)
          send(
            { action: 'move', id, parent, index: nodes.filter((n) => n.parent === parent && n.id !== id).length },
            'Move branch',
          )
        }}
      />
      <div className="ao-pair">
        <Press
          says="Move up"
          icon="up"
          look="plain"
          off={off || slot === 0}
          onPress={() => {
            send({ action: 'move', id, parent, index: slot - 1 }, 'Move up')
          }}
        />
        <Press
          says="Move down"
          icon="down"
          look="plain"
          off={off || slot === siblings.length - 1}
          onPress={() => {
            send({ action: 'move', id, parent, index: slot + 1 }, 'Move down')
          }}
        />
        <Press
          says="Promote node"
          icon="outdent"
          look="plain"
          off={off || parent === null}
          onPress={() => {
            send({ action: 'promote', id }, 'Promote node')
          }}
        />
        <Press
          says="Demote node"
          icon="indent"
          look="plain"
          off={off || slot === 0}
          onPress={() => {
            send({ action: 'demote', id }, 'Demote node')
          }}
        />
        <Press says="Add child" icon="plus" look="plain" off={off || nodes.length >= 128} onPress={() => insert(id)} />
        <Press
          says="Add sibling"
          icon="plus"
          look="plain"
          off={off || nodes.length >= 128}
          onPress={() => insert(parent)}
        />
      </div>
      <Press
        says={'Remove branch (' + String(subtree.size) + ')'}
        icon="minus"
        look="plain"
        off={off || subtree.size === nodes.length}
        onPress={() => {
          if (send({ action: 'remove', id }, 'Remove branch')) select(parent === null ? '' : String(parent))
        }}
      />
    </Part>
  )
}
