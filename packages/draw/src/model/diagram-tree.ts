import { z } from 'zod'
const id = z.number().int().positive().max(1_000_000)
const parent = id.nullable()
const text = z.string().trim().min(1).max(500)
const item = z.strictObject({ id, parent, text })
const nodes = z.array(item).min(1).max(128)
const layout = z.enum(['down', 'right'])
const index = z.number().int().nonnegative().max(127)
export const diagramFields = { id, parent, text, item, nodes, layout, index } as const
export const diagramChanges = [
  z.strictObject({ action: z.literal('add'), item, index: index.optional() }),
  z.strictObject({ action: z.literal('move'), id, parent, index }),
  z.strictObject({ action: z.literal('promote'), id }),
  z.strictObject({ action: z.literal('demote'), id }),
  z.strictObject({ action: z.literal('remove'), id }),
  z.strictObject({ action: z.literal('rename'), id, text }),
  z.strictObject({ action: z.literal('layout'), layout }),
] as const

type Node = z.infer<typeof item>
export interface DiagramTree {
  readonly nodes: readonly Node[]
  readonly layout: z.infer<typeof layout>
}

export function orderedDiagram(direction: DiagramTree['layout'], entries: readonly Node[]): DiagramTree | undefined {
  const list = nodes.safeParse(entries)
  if (!list.success || new Set(list.data.map((row) => row.id)).size !== list.data.length) return undefined
  const ordered: Node[] = []
  const visit = (parent: number | null): void => {
    for (const row of list.data)
      if (row.parent === parent) {
        ordered.push(row)
        visit(row.id)
      }
  }
  visit(null)
  return ordered.length === list.data.length ? { layout: direction, nodes: ordered } : undefined
}

export function revisedDiagram(
  tree: DiagramTree,
  edit: z.infer<(typeof diagramChanges)[number]>,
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
