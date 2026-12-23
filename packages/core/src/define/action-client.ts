import { z } from 'zod'
import { problemWith } from './input-problem.ts'
import { isRefusal, refuse, type Refusal } from './refusal.ts'

type Definitions = Readonly<Record<string, { readonly input: z.ZodObject; readonly reply: z.ZodObject }>>
type Key<D> = keyof D & string
type Input<D extends Definitions, N extends Key<D>> = z.input<D[N]['input']>
type Result<D extends Definitions, N extends Key<D>> = z.output<D[N]['reply']> | Refusal
type Transport<D> = (name: Key<D>, body: Readonly<Record<string, unknown>>) => Promise<unknown>
export interface PreparedAction<T> {
  readonly send: () => Promise<T>
}
export interface ActionClient<D extends Definitions> {
  readonly prepare: <N extends Key<D>>(name: N, input: Input<D, NoInfer<N>>) => PreparedAction<Result<D, N>> | Refusal
  readonly act: <N extends Key<D>>(name: N, input: Input<D, NoInfer<N>>) => Promise<Result<D, N>>
}
export type ActionClientFactory<D extends Definitions> = (send: Transport<D>) => ActionClient<D>

const json = z.record(z.string(), z.json())
const maximumDepth = 64,
  maximumSeparators = 500_000
function withinRequestLimits(value: unknown): boolean {
  let remaining = maximumSeparators
  function fits(item: unknown, depth: number): boolean {
    if (item === null || typeof item !== 'object') return true
    if (depth === maximumDepth) return false
    const entries: readonly unknown[] = Array.isArray(item) ? item : Object.values(item)
    remaining -= Math.max(entries.length - 1, 0)
    if (remaining < 0) return false
    for (const entry of entries) if (!fits(entry, depth + 1)) return false
    return true
  }
  return fits(value, 0)
}
function checkReply<Schema extends z.ZodType>(
  schema: Schema,
  answer: unknown,
  name: string,
): z.output<Schema> | Refusal {
  if (isRefusal(answer)) return answer
  const reply = z.safeParse(schema, answer)
  if (!reply.success) return refuse('invalid', 'Invalid ' + name + ' reply. ' + problemWith(reply.error))
  return reply.data
}
export function clientFor<D extends Definitions>(definitions: D, send: Transport<D>): ActionClient<D> {
  function prepare<N extends Key<D>>(name: N, input: Input<D, N>): PreparedAction<Result<D, N>> | Refusal {
    const definition = Object.hasOwn(definitions, name) ? definitions[name] : undefined
    if (definition === undefined) return refuse('invalid', 'Unknown action')
    if (!withinRequestLimits(input)) return refuse('invalid', 'Check the size and nesting of the action input')
    const checked = definition.input.safeParse(input)
    if (!checked.success) return refuse('invalid', problemWith(checked.error))
    const copy = json.safeParse(checked.data)
    if (!copy.success) return refuse('invalid', 'Supply JSON values for this action')
    return {
      send: async () => {
        const answer = await send(name, json.parse(copy.data))
        return checkReply<D[N]['reply']>(definition.reply, answer, name)
      },
    }
  }
  return {
    prepare,
    act: async (name, input) => {
      const ready = prepare(name, input)
      return isRefusal(ready) ? ready : ready.send()
    },
  }
}
