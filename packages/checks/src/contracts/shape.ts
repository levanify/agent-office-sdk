import { z } from 'zod'

export const kinds = ['string', 'number', 'integer', 'boolean', 'null', 'array', 'object'] as const
export type Kind = (typeof kinds)[number]
export type Word = string | number | boolean | null
export interface Forms { readonly by: string; readonly forms: Readonly<Record<string, readonly string[]>> }
export interface Shape {
  readonly type?: readonly Kind[] | undefined
  readonly anyOf?: readonly Shape[] | undefined
  readonly enum?: readonly Word[] | undefined
  readonly const?: Word | undefined
  readonly properties?: Readonly<Record<string, Shape>> | undefined
  readonly required?: readonly string[] | undefined
  readonly additionalProperties?: false | Shape | undefined
  readonly propertyNames?: Shape | undefined
  readonly items?: Shape | undefined
  readonly prefixItems?: readonly Shape[] | undefined
  readonly known?: readonly string[] | undefined
  readonly forms?: Forms | undefined
  readonly minLength?: number | undefined
  readonly maxLength?: number | undefined
  readonly minItems?: number | undefined
  readonly maxItems?: number | undefined
  readonly minimum?: number | undefined
  readonly maximum?: number | undefined
  readonly exclusiveMinimum?: number | undefined
  readonly exclusiveMaximum?: number | undefined
  readonly pattern?: string | undefined
  readonly format?: string | undefined
  readonly multipleOf?: number | undefined
  readonly uniqueItems?: boolean | undefined
  readonly default?: unknown
  readonly description?: string | undefined
}

const Type = z.enum(kinds), Plain = z.union([z.string(), z.number(), z.boolean(), z.null()]), size = z.number().optional(), noted = z.unknown().optional()
const inside = z.record(z.string(), z.unknown())
const Written = z.strictObject({
  type: z.union([Type, z.array(Type).min(1)]).optional(), anyOf: z.array(inside).min(1).optional(), oneOf: z.array(inside).min(1).optional(), enum: z.array(Plain).min(1).optional(), const: Plain.optional(),
  properties: z.record(z.string(), inside).optional(), required: z.array(z.string()).optional(), additionalProperties: z.union([z.literal(false), inside]).optional(), propertyNames: inside.optional(), items: z.union([z.literal(false), inside]).optional(), prefixItems: z.array(inside).optional(),
  'x-known': z.array(z.string()).optional(), 'x-forms': z.strictObject({ by: z.string(), forms: z.record(z.string(), z.array(z.string())) }).optional(),
  minLength: size, maxLength: size, minItems: size, maxItems: size, minimum: size, maximum: size, exclusiveMinimum: size, exclusiveMaximum: size, pattern: z.string().optional(), format: z.string().optional(), multipleOf: size, uniqueItems: z.boolean().optional(),
  default: noted, description: z.string().optional(), title: noted, examples: noted, $schema: noted, readOnly: noted,
})
export class NotUnderstood extends Error {
  readonly place: string
  constructor(place: string, problem: string) { super(problem); this.place = place }
}
const notes: ReadonlySet<string> = new Set(['$schema', 'title', 'examples', 'readOnly', 'description', 'default', 'anyOf', 'oneOf'])
const onlyTypes = (choices: readonly Shape[]): readonly Kind[] | undefined => {
  const types = choices.flatMap((c) => (c.type !== undefined && Object.entries(c).every(([name, value]) => name === 'type' || value === undefined) ? c.type : []))
  return types.length === choices.length ? [...new Set(types)] : undefined
}
export function readShape(written: unknown, at = ''): Shape {
  const read = Written.safeParse(written)
  if (!read.success) throw new NotUnderstood(at, `says something that this check does not know: ${read.error.issues.map((i) => `${i.path.join('.')} ${i.message}`).join(', ').slice(0, 300)}`)
  for (const name of Object.keys(read.data.properties ?? {})) if (!/^[A-Za-z][A-Za-z0-9]*$/.test(name)) throw new NotUnderstood(at, `has a field called "${name}". A name holds only letters and digits, or its place could be taken for another one`)
  const { type, anyOf, oneOf, properties, additionalProperties: more, propertyNames, items, prefixItems, 'x-known': known, 'x-forms': forms, $schema: _s, title: _t, examples: _e, readOnly: _r, ...rest } = read.data, choices = anyOf ?? oneOf
  const about = { ...(rest.description === undefined ? {} : { description: rest.description }), ...(rest.default === undefined ? {} : { default: rest.default }) }
  if (choices !== undefined) {
    const beside = Object.entries(read.data).filter(([name, value]) => !notes.has(name) && value !== undefined).map(([name]) => name)
    if (beside.length > 0) throw new NotUnderstood(at, `says ${beside.join(', ')} beside a choice`)
    const all = choices.map((c) => readShape(c, `${at}|`)).flatMap((c) => c.anyOf ?? [c]), types = onlyTypes(all)
    return types === undefined ? { ...about, anyOf: all } : { ...about, type: types }
  }
  return {
    ...rest, ...(type === undefined ? {} : { type: [type].flat() }), ...(known === undefined ? {} : { known }), ...(forms === undefined ? {} : { forms }),
    ...(properties === undefined ? {} : { properties: Object.fromEntries(Object.entries(properties).map(([name, s]) => [name, readShape(s, `${at}.${name}`)])) }),
    ...(more === undefined || (more !== false && Object.keys(more).length === 0) ? {} : { additionalProperties: more === false ? false : readShape(more, `${at}.*`) }),
    ...(propertyNames === undefined ? {} : { propertyNames: readShape(propertyNames, `${at}.name`) }), ...(items === undefined || items === false ? {} : { items: readShape(items, `${at}[]`) }), ...(prefixItems === undefined ? {} : { prefixItems: prefixItems.map((s, i) => readShape(s, `${at}[${i}]`)) }),
  }
}

export const own = <T>(of: Readonly<Record<string, T>> | undefined, name: string): T | undefined => (of !== undefined && Object.hasOwn(of, name) ? of[name] : undefined)
export const isSame = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b)
export const mapOf = (s: Shape): Shape | undefined => (typeof s.additionalProperties === 'object' ? s.additionalProperties : undefined)
export function labelOf(s: Shape): string {
  const word = Object.values(s.properties ?? {}).find((p) => p.const !== undefined)?.const
  if (word !== undefined) return `|${String(word)}`
  if (s.const !== undefined) return `|${String(s.const)}`
  const needs = s.required ?? []
  if (s.enum !== undefined) return '|words'
  return needs.length > 0 ? `|{${needs.toSorted().join(',')}}` : `|${s.type?.join(' ') ?? 'any'}${s.pattern === undefined ? '' : ' like'}`
}
export function walk(s: Shape, at: string, see: (s: Shape, at: string) => void): void {
  see(s, at)
  for (const [name, part] of Object.entries(s.properties ?? {})) walk(part, `${at}.${name}`, see)
  if (s.items !== undefined) walk(s.items, `${at}[]`, see)
  for (const [i, part] of (s.prefixItems ?? []).entries()) walk(part, `${at}[${i}]`, see)
  const map = mapOf(s)
  if (map !== undefined) walk(map, `${at}.*`, see)
  for (const choice of s.anyOf ?? []) walk(choice, `${at}${labelOf(choice)}`, see)
}
