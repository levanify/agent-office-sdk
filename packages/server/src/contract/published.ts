import { actions, reasons, type ActionName } from '@office/core'
import { z } from 'zod'
import { problemsIn } from './strict-form.ts'

const refusals = (): readonly string[] => [...reasons, 'not_found', 'no_session', 'closed', 'request_closed', 'went_back', 'moved', 'too_many', 'too_large', 'took_too_long', 'again', 'server', 'unreachable']
export interface PublishedEdit { readonly name: string; readonly does: string; readonly role: string; readonly refuses: readonly string[]; readonly input: z.ZodType; readonly example: unknown }
const inputOf = (schema: z.ZodType): unknown => z.toJSONSchema(schema, { io: 'input', unrepresentable: 'any' })

export class Contract {
  readonly #replies: ReadonlyMap<ActionName, unknown>
  constructor() { this.#replies = new Map([...ActionNames.options].map((name) => [name, z.toJSONSchema(actions[name].reply)])) }
  check(name: ActionName, reply: unknown): readonly string[] { return problemsIn(this.#replies.get(name) ?? {}, reply, name) }
  replyOf(name: ActionName): unknown { return this.#replies.get(name) }
  inputOf(name: ActionName): unknown { return inputOf(actions[name].input) }
  describe({ version, speaks }: { readonly version: string; readonly speaks: readonly string[] }, edits: ReadonlyMap<string, readonly PublishedEdit[]>): unknown {
    return {
      version, speaks, refusals: refusals(), actions: Object.fromEntries(Object.entries(actions).map(([name, a]) => [name, { kind: a.kind, role: a.role, does: a.does, ...('roles' in a ? { roles: a.roles } : {}), ...('order' in a ? { order: a.order } : {}), input: inputOf(a.input), reply: this.#replies.get(ActionNames.parse(name)), errors: refusals() }])),
      edits: Object.fromEntries([...edits].map(([type, list]) => [type, list.map((e) => ({ name: e.name, does: e.does, role: e.role, refuses: e.refuses, input: inputOf(e.input), example: e.example }))])),
    }
  }
}
const ActionNames = z.enum(['search', 'fetch', 'download', 'open', 'upload', 'create', 'edit', 'undo', 'restore', 'merge', 'share', 'delete', 'decide', 'session'])
