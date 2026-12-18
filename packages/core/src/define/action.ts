import { z } from 'zod'
import { fixed } from './fixed.ts'
import type { NonEmpty } from './ids.ts'
import type { Role } from './role.ts'

export type ActionKind = 'reads' | 'writes' | 'needs_person' | 'person_only'
export interface ActionParts<I extends z.ZodObject, O extends z.ZodObject> {
  readonly role: Role
  readonly does: string
  readonly input: I
  readonly reply: O
  readonly order?: string
  readonly roles?: Readonly<Record<string, Role>>
}
export interface Action<K extends ActionKind, I extends z.ZodObject, O extends z.ZodObject> extends ActionParts<I, O> { readonly kind: K }

const make = <const K extends ActionKind>(kind: K) => <I extends z.ZodObject, O extends z.ZodObject>(parts: ActionParts<I, O>): Action<K, I, O> =>
  fixed({ ...parts, kind })
export const reads = make('reads')
export const writes = make('writes')
export const needsPerson = make('needs_person')
export const personOnly = make('person_only')

export const taking = <const S extends z.core.$ZodLooseShape>(shape: S) => z.strictObject(shape)
export const giving = <const S extends z.core.$ZodLooseShape>(shape: S) => z.looseObject(shape)
export const word = (known: NonEmpty<string>) => z.string().meta({ 'x-known': known, description: `One of ${known.join(', ')}, or a word we add later` })
export const forms = (by: string, list: Readonly<Record<string, readonly string[]>>, always: readonly string[] = []) => ({ 'x-forms': { by, forms: Object.fromEntries(Object.entries(list).map(([word, fields]) => [word, [...fields, ...always]])) } })
