import { Result, Schema } from 'effect'
import { taking, readAs } from '@office/core'
const id = Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1_000_000))
const parent = Schema.NullOr(id)
const text = Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(500))
const item = taking({ id, parent, text })
const nodes = Schema.Array(item).check(Schema.isMinLength(1), Schema.isMaxLength(128))
const layout = Schema.Literals(['down', 'right'])
const index = Schema.Natural.check(Schema.isLessThanOrEqualTo(127))
export const diagramFields = { id, parent, text, item, nodes, layout, index } as const
export const diagramChanges = [
  taking({ action: Schema.Literal('add'), item, index: Schema.optional(index) }),
  taking({ action: Schema.Literal('move'), id, parent, index }),
  taking({ action: Schema.Literal('promote'), id }),
  taking({ action: Schema.Literal('demote'), id }),
  taking({ action: Schema.Literal('remove'), id }),
  taking({ action: Schema.Literal('rename'), id, text }),
  taking({ action: Schema.Literal('layout'), layout }),
] as const

type Node = typeof item.Type
export interface DiagramTree {
  readonly nodes: readonly Node[]
  readonly layout: typeof layout.Type
}

export function orderedDiagram(direction: DiagramTree['layout'], entries: readonly Node[]): DiagramTree | undefined {
  const list = readAs(nodes, entries)
  if (Result.isFailure(list) || new Set(list.success.map((row) => row.id)).size !== list.success.length)
    return undefined
  const ordered: Node[] = []
  const visit = (parent: number | null): void => {
    for (const row of list.success)
      if (row.parent === parent) {
        ordered.push(row)
        visit(row.id)
      }
  }
  visit(null)
  return ordered.length === list.success.length ? { layout: direction, nodes: ordered } : undefined
}

export function revisedDiagram(
  tree: DiagramTree,
  edit: (typeof diagramChanges)[number]['Type'],
): DiagramTree | undefined {
  if (edit.action === 'layout') return { ...tree, layout: edit.layout }
  const row = edit.action === 'add' ? edit.item : tree.nodes.find((node) => node.id === edit.id)
  if (!row) return undefined
  const siblings = tree.nodes.filter((node) => node.parent === row.parent)
  const beside = siblings.indexOf(row)
  const rest = edit.action === 'add' ? [...tree.nodes] : tree.nodes.filter((node) => node !== row)
  const ordered = (rows: readonly Node[]) => orderedDiagram(tree.layout, rows)
  const place = (under: number | null, slot?: number) => {
    const children = rest.filter((node) => node.parent === under)
    if (slot !== undefined && slot > children.length) return undefined
    const next = children[slot ?? children.length]
    rest.splice(next === undefined ? rest.length : rest.indexOf(next), 0, { ...row, parent: under })
    return ordered(rest)
  }
  switch (edit.action) {
    case 'add':
      return place(row.parent, edit.index)
    case 'move':
      return place(edit.parent, edit.index)
    case 'promote': {
      const owner = tree.nodes.find((node) => node.id === row.parent)
      if (!owner) return undefined
      return place(owner.parent, rest.filter((node) => node.parent === owner.parent).indexOf(owner) + 1)
    }
    case 'demote': {
      const prior = siblings[beside - 1]
      return prior === undefined ? undefined : place(prior.id)
    }
    case 'rename':
      return ordered(tree.nodes.map((node) => (node === row ? { ...node, text: edit.text } : node)))
    case 'remove': {
      const removed = new Set([row.id])
      for (const node of tree.nodes) if (node.parent !== null && removed.has(node.parent)) removed.add(node.id)
      return ordered(rest.filter((node) => !removed.has(node.id)))
    }
  }
}
