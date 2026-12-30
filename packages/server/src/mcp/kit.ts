import type { AgentIdentity, People } from '@agent-access/client'
import type { KitItem, KitTool } from '@agent-kit/product'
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
const kitOf = (name: ActionName): KitTool => ({
  v: 1,
  actionVersion: 1,
  retry: actions[name].kind === 'reads' ? 'read' : name === 'create' ? 'key' : 'reconcile',
  ...(name === 'open' ? { reference: ['id'] } : {}),
  ...(calledByPanel.has(name) ? { panel: true } : {}),
  ...(name === 'search' ? { home: { search: 'query' } } : {}),
})
export const forKit = (tool: Tool) => ({ ...tool, _meta: { ...Meta.parse(tool['_meta']), kit: kitOf(tool.name) } })
export function kitItems(
  name: ActionName,
  reply: Readonly<Record<string, unknown>>,
  types: Doors['types'],
): { readonly _meta?: { readonly kit: { readonly items: readonly KitItem[] } } } {
  if (name !== 'search') return {}
  const files = Results.parse(reply['results']).filter(({ type }) => types.has(type))
  const items = files
    .filter(({ id }, index) => files.findIndex((file) => file.id === id) === index)
    .slice(0, mostItems)
    .map(({ at, place, ...file }): KitItem => {
      const part = place === undefined ? {} : { place }
      return {
        ...file,
        ...(at === undefined ? {} : { at }),
        ...part,
        open: { tool: 'open', arguments: { id: file.id, ...part } },
      }
    })
  return { _meta: { kit: { items } } }
}

const OurId = z.string().regex(/^[a-z]{1,2}_[0-9A-Za-z]{22}$/)
type Outcome = Parameters<People['record']>[1]['outcome']
export interface Called {
  readonly people: People
  readonly agent: AgentIdentity
  readonly trace: string | null
}
export async function recorded<T>(
  { people, agent, trace }: Called,
  action: ActionName,
  id: unknown,
  carryOut: () => Promise<{ readonly outcome: Outcome; readonly id?: unknown; readonly gives: T }>,
): Promise<T> {
  const from = performance.now(),
    { outcome, id: made, gives } = await carryOut()
  people.record(agent, {
    action,
    outcome,
    trace,
    item: OurId.safeParse(made).data ?? OurId.safeParse(id).data ?? null,
    ms: performance.now() - from,
  })
  return gives
}
