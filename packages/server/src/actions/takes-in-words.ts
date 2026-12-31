import { Schema } from 'effect'
import { giving, jsonSchema } from '@office/core'

interface Shape {
  readonly type?: string | readonly string[] | undefined
  readonly description?: string | undefined
  readonly enum?: readonly unknown[] | undefined
  readonly const?: unknown
  readonly pattern?: string | undefined
  readonly minimum?: number | undefined
  readonly maximum?: number | undefined
  readonly items?: Shape | undefined
  readonly anyOf?: readonly Shape[] | undefined
  readonly oneOf?: readonly Shape[] | undefined
  readonly properties?: Readonly<Record<string, Shape>> | undefined
  readonly required?: readonly string[] | undefined
  readonly additionalProperties?: boolean | Shape | undefined
  readonly prefixItems?: readonly Shape[] | undefined
}
const ShapeForm: Schema.Codec<Shape, unknown> = Schema.suspend(() =>
  giving({
    type: Schema.optional(Schema.Union([Schema.String, Schema.Array(Schema.String)])),
    description: Schema.optional(Schema.String),
    enum: Schema.optional(Schema.Array(Schema.Unknown)),
    const: Schema.optional(Schema.Unknown),
    pattern: Schema.optional(Schema.String),
    minimum: Schema.optional(Schema.Finite),
    maximum: Schema.optional(Schema.Finite),
    items: Schema.optional(ShapeForm),
    anyOf: Schema.optional(Schema.Array(ShapeForm)),
    oneOf: Schema.optional(Schema.Array(ShapeForm)),
    properties: Schema.optional(Schema.Record(Schema.String, ShapeForm)),
    required: Schema.optional(Schema.Array(Schema.String)),
    additionalProperties: Schema.optional(Schema.Union([Schema.Boolean, ShapeForm])),
    prefixItems: Schema.optional(Schema.Array(ShapeForm)),
  }),
)
export interface Described {
  readonly name: string
  readonly takes: Schema.Codec<unknown, unknown>
}
export interface InWords {
  readonly takes: ReadonlyMap<string, string>
  readonly shared: Readonly<Record<string, string>>
}
const worthAName = 30,
  farthest = 1_000_000,
  mostChoices = 30,
  firstChoices = 14
const shapeOf = (takes: Schema.Codec<unknown, unknown>): Shape =>
  Schema.decodeUnknownSync(ShapeForm)(jsonSchema(takes, 'input'))
const partsOf = (s: Shape): readonly (readonly [string, Shape])[] => [
  ...Object.entries(s.properties ?? {}),
  ...[...(s.anyOf ?? []), ...(s.oneOf ?? []), ...(s.prefixItems ?? [])].map((x) => ['', x] as const),
  ...(s.items === undefined ? [] : [['one', s.items] as const]),
  ...(typeof s.additionalProperties === 'object' ? [['each', s.additionalProperties] as const] : []),
]
const limits = ({ minimum, maximum }: Shape): string => {
  const from = minimum !== undefined && Math.abs(minimum) < farthest ? minimum : undefined,
    to = maximum !== undefined && Math.abs(maximum) < farthest ? maximum : undefined
  return from === undefined && to === undefined ? '' : ` ${from ?? ''}..${to ?? ''}`
}
const fieldName = (name: string): string => (/^[A-Za-z_]\w*$/.test(name) ? name : JSON.stringify(name))
const quoted = (value: unknown): string => (typeof value === 'string' ? `'${value}'` : JSON.stringify(value))
const called = (field: string): string =>
  `${field.slice(0, 1).toUpperCase()}${
    field === 'series'
      ? 'eries'
      : field
          .slice(1)
          .replace(/ies$/, 'y')
          .replace(/([^s])s$/, '$1')
  }`

class Writing {
  readonly #names = new Map<string, string>()
  readonly #texts = new Map<string, string>()
  readonly #isAlone: boolean
  readonly #short: boolean
  constructor(all: readonly Shape[], short = false) {
    this.#short = short
    this.#isAlone = all.length < 2
    const seen = new Map<
      string,
      { readonly count: number; readonly fields: readonly string[]; readonly shape: Shape }
    >()
    const look = (shape: Shape, field: string): void => {
      const key = JSON.stringify(shape),
        { count = 0, fields = [] } = seen.get(key) ?? {}
      seen.set(key, { count: count + 1, fields: field === '' ? fields : [...fields, field], shape })
      if (count === 0)
        for (const [name, part] of partsOf(shape))
          look(part, name === '' || name === 'one' || name === 'each' ? field : name)
    }
    for (const shape of all) for (const [name, part] of partsOf(shape)) look(part, name)
    const taken = new Set<string>()
    let index = 0
    const alphabet = 'ACDEFGHJKLMOPQRSUVWXYZabcdefghijklmnopqrstuvwxyz'
    const compactName = (next: number) => {
      return (
        alphabet.charAt(next % alphabet.length) +
        (next < alphabet.length ? '' : String(Math.floor(next / alphabet.length)))
      )
    }
    for (const [key, { count, fields, shape }] of seen) {
      if (count < 2) continue
      const text = this.#written(shape)
      if (short) {
        const width = compactName(index).length
        const saved = (count - 1) * (text.length - width)
        const overhead = 2 * width + 6
        if (saved <= overhead) continue
        this.#names.set(key, compactName(index++))
        continue
      }
      if (text.length < worthAName) continue
      const [most = 'value'] = [...Map.groupBy(fields, (f) => f)]
          .sort((a, b) => b[1].length - a[1].length)
          .map(([name]) => name),
        base = called(most)
      let name = base
      for (let n = 2; taken.has(name); n++) name = `${base}${n}`
      taken.add(name)
      this.#names.set(key, name)
    }
  }
  get shared(): Readonly<Record<string, string>> {
    return Object.fromEntries(this.#texts)
  }
  of(shape: Shape): string {
    const key = JSON.stringify(shape),
      name = this.#names.get(key)
    if (name === undefined) return this.#written(shape)
    if (this.#texts.has(name)) return name
    const text = this.#written(shape)
    if (!this.#short && text.length < worthAName) return text
    this.#texts.set(name, text)
    return name
  }
  #written(shape: Shape): string {
    return `${this.#bare(shape)}${shape.description === undefined ? '' : this.#isAlone ? ` /* ${shape.description} */` : `‹${shape.description}›`}`
  }
  #type(name: string, value: string): string {
    if (!this.#short) return value
    this.#texts.set(name, value)
    return name
  }
  #bare(s: Shape): string {
    const either = s.anyOf ?? s.oneOf
    if (either !== undefined) return [...new Set(either.map((x) => this.of(x)))].join(this.#isAlone ? ' | ' : '|')
    if (s.const !== undefined) return quoted(s.const)
    if (s.enum !== undefined)
      return s.enum.length > mostChoices && !this.#isAlone
        ? `${s.enum.slice(0, firstChoices).map(quoted).join('|')} | ... /* ${s.enum.length} in all. Ask for this edit alone to see them */`
        : s.enum.map(quoted).join(this.#isAlone ? ' | ' : '|')
    if (s.prefixItems !== undefined) return `[${s.prefixItems.map((x) => this.of(x)).join(', ')}]`
    if (typeof s.type === 'object')
      return s.type.map((type) => this.#bare({ ...s, type })).join(this.#isAlone ? ' | ' : '|')
    switch (s.type) {
      case 'array': {
        const one = s.items === undefined ? 'any' : this.of(s.items)
        return /[ |]/.test(one) && !one.startsWith('{') ? `(${one})[]` : `${one}[]`
      }
      case 'object':
        return this.fields(s)
      case 'integer':
        return (this.#isAlone ? 'whole number' : this.#type('I', 'int')) + limits(s)
      case 'boolean':
        return this.#isAlone ? 'boolean' : this.#type('B', 'bool')
      case 'number':
        return this.#type('N', 'number') + limits(s)
      case 'string':
        return s.pattern !== undefined && s.description === undefined
          ? `string like ${s.pattern}`
          : this.#isAlone
            ? 'string'
            : this.#type('T', 'text')
      case undefined:
        return 'any'
      default:
        return s.type
    }
  }
  fields({ properties, required = [], additionalProperties: more }: Shape): string {
    const space = this.#isAlone ? ' ' : ''
    const rest = typeof more === 'object' ? [`[name]:${space}${this.of(more)}`] : []
    const all = [
      ...Object.entries(properties ?? {}).map(
        ([name, shape]) => `${fieldName(name)}${required.includes(name) ? '' : '?'}:${space}${this.of(shape)}`,
      ),
      ...rest,
    ]
    return all.length === 0 ? '{}' : `{${space}${all.join(',' + space)}${space}}`
  }
}
export function takesInWords(edits: readonly Described[]): InWords {
  const shapes = edits.map((e) => [e.name, shapeOf(e.takes)] as const)
  const write = (short: boolean): InWords => {
    const writing = new Writing(
      shapes.map(([, s]) => s),
      short,
    )
    const takes = new Map(shapes.map(([name, s]) => [name, writing.of(s)]))
    return { takes, shared: writing.shared }
  }
  const usual = write(false)
  if (shapes.length < 3) return usual
  const size = (reply: InWords) =>
    JSON.stringify([...reply.takes.values()]).length +
    (Object.keys(reply.shared).length === 0 ? 0 : JSON.stringify({ shared: reply.shared }).length)
  const compact = write(true)
  return size(compact) < size(usual) ? compact : usual
}
function below(shape: Shape, step: string): Shape | undefined {
  if (/^\[\d+\]$/.test(step))
    return (
      shape.items ??
      [...(shape.anyOf ?? []), ...(shape.oneOf ?? [])].map((b) => below(b, step)).find((x) => x !== undefined)
    )
  return (
    shape.properties?.[step] ??
    [...(shape.anyOf ?? []), ...(shape.oneOf ?? [])].map((b) => below(b, step)).find((x) => x !== undefined)
  )
}
const longestHint = 1_500
export function rightForm(takes: Schema.Codec<unknown, unknown>, problem: string): string | undefined {
  const said =
      / is not known in ([\w.[\]]+)/.exec(problem)?.[1] ??
      /^(?:Edit \d+: )?([\w.[\]]+)(?:: | is missing| has to be| is not right)/.exec(problem)?.[1] ??
      '',
    onTheWay: (readonly [string, Shape])[] = [['this edit', shapeOf(takes)]]
  for (const step of said.match(/\w+|\[\d+\]/g) ?? []) {
    const [path, here] = onTheWay.at(-1) ?? ['', {}],
      next = below(here, step)
    if (next === undefined) break
    onTheWay.push([
      onTheWay.length === 1 ? `"${step}"` : path.replace(/"$/, `${step.startsWith('[') ? '' : '.'}${step}"`),
      next,
    ])
  }
  const from = onTheWay.findLastIndex(([, shape]) => shape.anyOf !== undefined || shape.oneOf !== undefined),
    writing = new Writing([])
  return onTheWay
    .slice(Math.max(from, Math.min(1, onTheWay.length - 1)))
    .map(([path, shape]) => `${path} takes ${writing.of(shape)}`)
    .find((text) => text.length <= longestHint)
}
