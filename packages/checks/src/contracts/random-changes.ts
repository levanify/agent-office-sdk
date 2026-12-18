import { z } from 'zod'

export type Json = Readonly<Record<string, unknown>>
const Schema = z.looseObject({
  type: z.union([z.string(), z.array(z.string())]).optional(), anyOf: z.array(z.record(z.string(), z.unknown())).optional(), oneOf: z.array(z.record(z.string(), z.unknown())).optional(), enum: z.array(z.unknown()).optional(), properties: z.record(z.string(), z.record(z.string(), z.unknown())).optional(),
  required: z.array(z.string()).optional(), items: z.union([z.literal(false), z.record(z.string(), z.unknown())]).optional(), additionalProperties: z.union([z.literal(false), z.record(z.string(), z.unknown())]).optional(),
  minLength: z.number().optional(), maxLength: z.number().optional(), minItems: z.number().optional(), maxItems: z.number().optional(), minimum: z.number().optional(), maximum: z.number().optional(), exclusiveMinimum: z.number().optional(), default: z.unknown().optional(),
})
export class Random {
  #seed: number
  constructor(seed: number) { this.#seed = seed }
  below(n: number): number { this.#seed = Math.imul(this.#seed ^ (this.#seed >>> 15), 2_246_822_519) + 1_831_565_813 | 0; return ((this.#seed ^ (this.#seed >>> 13)) >>> 0) % n }
  one<T>(list: readonly T[]): T { const found = list[this.below(list.length)]; if (found === undefined) throw new Error('Nothing to choose from'); return found }
}
const samples = ['', 'x', 'Revenue!C12', '#1F3A5F', 'a_1', 'done', '2026-12-19', 'x'.repeat(130), 'Name1']
export function valueOf(schema: unknown, random: Random, depth = 0): unknown {
  const s = Schema.parse(schema), choices = s.anyOf ?? s.oneOf
  if (choices !== undefined) return valueOf(random.one(choices), random, depth)
  if (s['const'] !== undefined) return s['const']
  if (s.enum !== undefined) return random.one(s.enum)
  const type = s.type === undefined ? random.one(['string', 'number', 'boolean']) : random.one([s.type].flat())
  if (type === 'null') return null
  if (type === 'boolean') return random.below(2) === 0
  if (type === 'string') { const most = s.maxLength ?? 400, word = random.one([...samples, 'y'.repeat(Math.min(most, 400)), 'z'.repeat(s.minLength ?? 0)]); return word.slice(0, most).padEnd(s.minLength ?? 0, 'q') }
  if (type === 'number' || type === 'integer') { const least = s.minimum ?? (s.exclusiveMinimum === undefined ? -5 : s.exclusiveMinimum + 1), most = s.maximum ?? least + 10; return random.one([least, most, Math.min(most, least + random.below(9)), ...(type === 'number' && least + 0.5 <= most ? [least + 0.5] : [])]) }
  if (type === 'array') { const least = s.minItems ?? 0, count = Math.min(s.maxItems ?? 4, random.one([least, least + 1, least + 2])); return s.items === undefined || s.items === false ? [] : Array.from({ length: count }, () => valueOf(s.items, random, depth + 1)) }
  const made = Object.entries(s.properties ?? {}).filter(([name]) => s.required?.includes(name) === true || (depth < 5 && random.below(3) === 0)).map(([name, part]): readonly [string, unknown] => [name, valueOf(part, random, depth + 1)])
  return Object.fromEntries([...made, ...(s.additionalProperties !== false && random.below(3) === 0 ? [['later', 1] as const] : [])])
}

type Edit = (s: z.infer<typeof Schema>, random: Random) => Json | undefined
const edits: readonly Edit[] = [
  (s, random) => { const name = random.one([...Object.keys(s.properties ?? {}), '']); return name === '' ? undefined : { ...s, properties: Object.fromEntries(Object.entries(s.properties ?? {}).filter(([n]) => n !== name)), required: (s.required ?? []).filter((n) => n !== name) } },
  (s, random) => { const names = Object.keys(s.properties ?? {}).filter((n) => s.required?.includes(n) !== true); return names.length === 0 ? undefined : { ...s, required: [...(s.required ?? []), random.one(names)] } },
  (s, random) => ((s.required ?? []).length === 0 ? undefined : { ...s, required: (s.required ?? []).toSpliced(random.below(s.required?.length ?? 1), 1) }),
  (s) => (s.properties === undefined ? undefined : { ...s, properties: { ...s.properties, brandNew: { type: 'string' } } }),
  (s, random) => (s.maxLength === undefined ? undefined : { ...s, maxLength: random.below(2) === 0 ? s.maxLength + 10 : Math.max(0, s.maxLength - 1) }),
  (s, random) => (s.maximum === undefined ? undefined : { ...s, maximum: random.below(2) === 0 ? s.maximum - 1 : s.maximum + 1 }),
  (s, random) => (s.minimum === undefined ? undefined : { ...s, minimum: random.below(2) === 0 ? s.minimum - 1 : s.minimum + 1 }),
  (s, random) => (s.maxItems === undefined ? { ...s, ...(s.type === 'array' ? { maxItems: 1 } : {}) } : { ...s, maxItems: random.below(2) === 0 ? s.maxItems + 1 : s.maxItems - 1 }),
  (s, random) => (s.enum === undefined || s.enum.length < 2 ? undefined : { ...s, enum: random.below(2) === 0 ? [...s.enum, 'brandNew'] : s.enum.slice(1) }),
  (s, random) => (typeof s.type !== 'string' || s.type === 'object' || s.type === 'array' ? undefined : { ...s, type: random.one(['string', 'integer', 'number', 'boolean'].filter((t) => t !== s.type)) }),
  (s) => (s.anyOf === undefined || s.anyOf.length < 2 ? undefined : { ...s, anyOf: s.anyOf.slice(1) }),
  (s) => (s.anyOf === undefined ? undefined : { ...s, anyOf: [...s.anyOf, { type: 'object', properties: { kind: { type: 'string', const: 'brandNew' } }, required: ['kind'], additionalProperties: false }] }),
  (s) => (s.type === 'object' ? { ...s, additionalProperties: s.additionalProperties === false ? {} : false } : undefined),
]
export function changedSomewhere(schema: unknown, random: Random): unknown {
  const s = Schema.parse(schema), ways: (() => unknown)[] = []
  if (s.items !== undefined && s.items !== false) ways.push(() => ({ ...s, items: changedSomewhere(s.items, random) }))
  for (const [name, part] of Object.entries(s.properties ?? {})) ways.push(() => ({ ...s, properties: { ...s.properties, [name]: changedSomewhere(part, random) } }))
  for (const [i, part] of (s.anyOf ?? []).entries()) ways.push(() => ({ ...s, anyOf: (s.anyOf ?? []).with(i, Schema.parse(changedSomewhere(part, random))) }))
  if (ways.length > 0 && random.below(4) > 0) return random.one(ways)()
  return random.one(edits)(s, random) ?? (ways.length > 0 ? random.one(ways)() : s)
}
