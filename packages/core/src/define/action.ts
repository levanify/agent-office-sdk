import * as Schema from 'effect/Schema'
import { exactly } from './exactly.ts'
import { fixed } from './fixed.ts'
import type { NonEmpty } from './ids.ts'
import type { Role } from './role.ts'

export type Fields = Schema.Codec<object, unknown>

export type ActionKind = 'reads' | 'writes' | 'needs_person' | 'person_only'
export interface ActionParts<I extends Fields, O extends Fields> {
  readonly role: Role
  readonly does: string
  readonly input: I
  readonly reply: O
  readonly order?: string
  readonly roles?: Readonly<Record<string, Role>>
}
export interface Action<K extends ActionKind, I extends Fields, O extends Fields> extends ActionParts<I, O> {
  readonly kind: K
}

const make =
  <const K extends ActionKind>(kind: K) =>
  <I extends Fields, O extends Fields>(parts: ActionParts<I, O>): Action<K, I, O> =>
    fixed({ ...parts, kind })
export const reads = make('reads')
export const writes = make('writes')
export const needsPerson = make('needs_person')
export const personOnly = make('person_only')

export const taking = <const S extends Schema.Struct.Fields>(shape: S) => exactly(shape)
const others = Schema.Record(Schema.String, Schema.Unknown.annotate({ loose: true }))
export const giving = <const S extends Schema.Struct.Fields>(shape: S) =>
  Schema.StructWithRest(Schema.Struct(shape), [others])
export const word = (known: NonEmpty<string>) =>
  Schema.String.annotate({ 'x-known': known, description: `One of ${known.join(', ')}, or a word we add later` })
export const forms = (
  by: string,
  list: Readonly<Record<string, readonly string[]>>,
  always: readonly string[] = [],
) => ({
  'x-forms': {
    by,
    forms: Object.fromEntries(Object.entries(list).map(([word, fields]) => [word, [...fields, ...always]])),
  },
})
