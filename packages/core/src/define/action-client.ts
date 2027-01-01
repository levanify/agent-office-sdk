import * as Read from 'effect/Result'
import * as Schema from 'effect/Schema'
import { ownData } from './own-data.ts'
import { readAs } from './read-as.ts'
import { problemWith } from './input-problem.ts'
import { isRefusal, refuse, type Refusal } from './refusal.ts'

type Definitions = Readonly<
  Record<string, { readonly input: Schema.Codec<object, unknown>; readonly reply: Schema.Codec<object, unknown> }>
>
type Key<D> = keyof D & string
type Input<D extends Definitions, N extends Key<D>> = D[N]['input']['Encoded']
type Result<D extends Definitions, N extends Key<D>> = D[N]['reply']['Type'] | Refusal
type Transport<D> = (name: Key<D>, body: Readonly<Record<string, unknown>>) => Promise<unknown>
export interface PreparedAction<T> {
  readonly send: () => Promise<T>
}
export interface ActionClient<D extends Definitions> {
  readonly prepare: <N extends Key<D>>(name: N, input: Input<D, NoInfer<N>>) => PreparedAction<Result<D, N>> | Refusal
  readonly act: <N extends Key<D>>(name: N, input: Input<D, NoInfer<N>>) => Promise<Result<D, N>>
}
export type ActionClientFactory<D extends Definitions> = (send: Transport<D>) => ActionClient<D>

type Json = string | number | boolean | null | readonly Json[] | { readonly [key: string]: Json }
const Json: Schema.Codec<Json> = Schema.suspend(() =>
  Schema.Union([
    Schema.String,
    Schema.Finite,
    Schema.Boolean,
    Schema.Null,
    Schema.Array(Json),
    Schema.Record(Schema.String, Json),
  ]),
)
const json = Schema.Record(Schema.String, Json)
const readJson = ownData(json)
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
function checkReply<S extends Schema.Codec<unknown, unknown>>(
  schema: S,
  answer: unknown,
  name: string,
): S['Type'] | Refusal {
  if (isRefusal(answer)) return answer
  const reply = readAs(schema, answer)
  if (Read.isFailure(reply)) return refuse('invalid', 'Invalid ' + name + ' reply. ' + problemWith(reply.failure))
  return reply.success
}
export function clientFor<D extends Definitions>(definitions: D, send: Transport<D>): ActionClient<D> {
  function prepare<N extends Key<D>>(name: N, input: Input<D, N>): PreparedAction<Result<D, N>> | Refusal {
    const definition = Object.hasOwn(definitions, name) ? definitions[name] : undefined
    if (definition === undefined) return refuse('invalid', 'Unknown action')
    if (!withinRequestLimits(input)) return refuse('invalid', 'Check the size and nesting of the action input')
    const checked = readAs(definition.input, input)
    if (Read.isFailure(checked)) return refuse('invalid', problemWith(checked.failure))
    const copy = readAs(json, checked.success)
    if (Read.isFailure(copy)) return refuse('invalid', 'Supply JSON values for this action')
    return {
      send: async () => {
        const answer = await send(name, readJson(copy.success))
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
