import { actions, type ActionName } from '@office/core'
import { z } from 'zod'
import type { Doors } from '../http/doors.ts'
import type { Tool } from './tool-list.ts'

const mostItems = 30
const Results = z.array(
  z.object({
    id: z.string(),
    type: z.string(),
    title: z.string(),
    at: z.string().optional(),
    place: z.string().optional(),
  }),
)
const calledByPanel: ReadonlySet<ActionName> = new Set<ActionName>(['fetch', 'edit', 'undo'])
const Meta = z.record(z.string(), z.unknown()).optional()
export const forKit = (tool: Tool) => ({
  ...tool,
  _meta: {
    ...Meta.parse(tool['_meta']),
    kit: {
      v: 1,
      actionVersion: 1,
      retry: actions[tool.name].kind === 'reads' ? 'read' : tool.name === 'create' ? 'key' : 'reconcile',
      ...(tool.name === 'open' ? { reference: ['id'] } : {}),
      ...(calledByPanel.has(tool.name) ? { panel: true } : {}),
      ...(tool.name === 'search' ? { home: { search: 'query' } } : {}),
    },
  },
})
export function kitItems(
  name: ActionName,
  reply: Readonly<Record<string, unknown>>,
  types: Doors['types'],
): { readonly _meta?: { readonly kit: object } } {
  if (name !== 'search') return {}
  const files = Results.parse(reply['results']).filter(({ type }) => types.has(type))
  const items = files
    .filter(({ id }, index) => files.findIndex((file) => file.id === id) === index)
    .slice(0, mostItems)
    .map(({ place, ...file }) => {
      const at = place === undefined ? {} : { place }
      return { ...file, ...at, open: { tool: 'open', arguments: { id: file.id, ...at } } }
    })
  return { _meta: { kit: { items } } }
}
