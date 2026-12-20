import { isRefusal, refuse } from '@office/core'
import { branchTree, type Branch } from '../model/branches.ts'
import { ancestry, origin, type BoardReader } from '../model/frame.ts'
import { objectId } from '../model/spatial-index.ts'

interface Node extends Branch { readonly x: number; readonly y: number }

function rows(branches: readonly Branch[]) {
  const order = branchTree(branches)
  const spans = new Map<Branch['parent'], number>()
  for (let i = order.length - 1; i >= 0; i--) {
    const item = order[i]?.item
    if (item === undefined) continue
    spans.set(item.parent, (spans.get(item.parent) ?? 0) + (spans.get(item.id) ?? 1))
  }
  const offsets = new Map<Branch['parent'], number>()
  return order.map(({ item, depth }) => {
    const start = offsets.get(item.parent) ?? 0, span = spans.get(item.id) ?? 1
    offsets.set(item.id, start)
    offsets.set(item.parent, start + span)
    return { item, depth, center: start + (span - 1) / 2 }
  })
}

export function mindMap(session: { readonly reader: BoardReader | undefined }, id: string) {
  const key = objectId.safeParse(id)
  let previous = new Map<Branch['id'], Node>()
  let source: readonly Branch[] | undefined
  let positions = rows([])
  function layout() {
    if (!key.success) return refuse('invalid', 'Choose a frame ID')
    const state = session.reader
    const frame = state?.frames.get(key.data)
    if (state === undefined || frame === undefined) return refuse('deleted', 'Open an existing map')
    const parents = ancestry(state, frame.id)
    if (isRefusal(parents)) return parents
    const point = origin(parents)
    const root = { id: frame.id, label: frame.label, x: point.x + frame.width / 2, y: point.y + frame.height / 2 }
    if (frame.branches !== source) {
      source = frame.branches
      positions = rows(source ?? [])
    }
    const current = new Map<Branch['id'], Node>(), changed: string[] = []
    for (const { item, depth, center } of positions) {
      const x = root.x + depth * 240, y = root.y + center * 80
      const prior = previous.get(item.id)
      if (prior?.x === x && prior.y === y && prior.parent === item.parent && prior.label === item.label) {
        current.set(item.id, prior)
      } else {
        current.set(item.id, Object.freeze({ ...item, x, y }))
        changed.push(item.id)
      }
    }
    const removed = Array.from(previous.keys()).filter(item => !current.has(item))
    previous = current
    return { root, nodes: Array.from(current.values()), changed, removed }
  }
  return Object.freeze({ layout })
}
