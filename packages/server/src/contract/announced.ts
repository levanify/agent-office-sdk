import { Result, Schema } from 'effect'
import { giving, readAs } from '@office/core'

export const Announced = Schema.Struct({
  announced: Schema.Record(Schema.String, Schema.String),
  able: Schema.Record(Schema.String, Schema.String),
  early: Schema.optional(Schema.String),
})
export type Announced = typeof Announced.Type

const Described = Schema.Struct({
  speaks: Schema.Array(Schema.String),
  refusals: Schema.Array(Schema.String),
  actions: Schema.Record(Schema.String, Schema.Struct({ input: Schema.Unknown, reply: Schema.Unknown })),
  edits: Schema.Record(Schema.String, Schema.Array(Schema.Struct({ name: Schema.String, input: Schema.Unknown }))),
})
const written = Schema.decodeUnknownResult(Schema.fromJsonString(Described))
const Shape = giving({
  properties: Schema.optional(Schema.Record(Schema.String, Schema.Unknown)),
  anyOf: Schema.optional(Schema.Array(Schema.Unknown)),
  oneOf: Schema.optional(Schema.Array(Schema.Unknown)),
  allOf: Schema.optional(Schema.Array(Schema.Unknown)),
})
function fieldsOf(shape: unknown): readonly string[] {
  const read = readAs(Shape, shape)
  if (Result.isFailure(read)) return []
  const { properties = {}, anyOf = [], oneOf = [], allOf = [] } = read.success
  return [...Object.keys(properties), ...[...anyOf, ...oneOf, ...allOf].flatMap(fieldsOf)]
}
export const nameOfEdit = (type: string, edit: string): string => `edit ${type} ${edit}`
export interface AlsoPromised {
  readonly addresses: readonly string[]
  readonly records: ReadonlyMap<string, readonly string[]>
}
export function namesIn(description: unknown, { addresses, records }: AlsoPromised): readonly string[] {
  const { speaks, refusals, actions, edits } = Result.getOrThrow(written(JSON.stringify(description)))
  return [
    ...new Set([
      ...speaks.map((v) => `version ${v}`),
      ...refusals.map((r) => `refusal ${r}`),
      ...addresses.map((a) => `address ${a}`),
      ...Object.entries(actions).flatMap(([name, { input, reply }]) => [
        `action ${name}`,
        ...fieldsOf(input).map((f) => `action ${name} takes ${f}`),
        ...fieldsOf(reply).map((f) => `action ${name} gives ${f}`),
      ]),
      ...Object.entries(edits).flatMap(([type, all]) =>
        all.flatMap(({ name, input }) => [
          nameOfEdit(type, name),
          ...fieldsOf(input).map((f) => `${nameOfEdit(type, name)} takes ${f}`),
        ]),
      ),
      ...[...records].flatMap(([type, steps]) => steps.map((s) => `record ${type} ${s}`)),
    ]),
  ].sort()
}
export function lackingIn(promised: Iterable<string>, able: Iterable<string>): readonly string[] {
  const here = new Set(able)
  return [...promised].filter((name) => !here.has(name)).sort()
}
export const withoutEarly = ({ announced, able, early }: Announced): Announced => ({
  announced: Object.fromEntries(Object.entries(announced).filter(([, on]) => on !== early)),
  able,
})
export const takenOff = (was: Announced, is: Announced): readonly string[] =>
  Object.entries(was.announced)
    .filter(([name, on]) => is.announced[name] !== on)
    .map(([name]) => name)
    .sort()
const sorted = (all: ReadonlyMap<string, string>): Readonly<Record<string, string>> =>
  Object.fromEntries([...all].sort(([a], [b]) => (a < b ? -1 : 1)))
export function atRelease({ announced, able }: Announced, now: readonly string[], on: string): Announced {
  const isFirst = Object.keys(announced).length + Object.keys(able).length === 0,
    all = new Map(Object.entries(announced)),
    waits = new Map<string, string>()
  for (const name of now)
    if (!all.has(name)) {
      const since = able[name]
      if (isFirst || (since !== undefined && since < on)) all.set(name, on)
      else waits.set(name, since ?? on)
    }
  return { announced: sorted(all), able: sorted(waits) }
}
