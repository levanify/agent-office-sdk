import * as SchemaAST from 'effect/SchemaAST'
import type * as Schema from 'effect/Schema'
import {
  choicesOf,
  isClosed,
  isLoose,
  isRewritten,
  outerOf,
  rulesOf,
  saidOf,
  withoutUndefined,
  type Literal,
} from './schema-parts.ts'

export type Side = 'input' | 'output'
type Described = Record<string, unknown>
export type Change = (ast: SchemaAST.AST, printed: Readonly<Described>) => Described
const escaped = (text: string): string => text.replaceAll(/[.*+?^${}()|[\]\\]/g, String.raw`\$&`)
const said = new Set([
  'title',
  'description',
  'default',
  'examples',
  'deprecated',
  'readOnly',
  'writeOnly',
  'format',
  'pattern',
])
function wordsOf(ast: SchemaAST.AST): Described {
  return Object.fromEntries(
    Object.entries(saidOf(ast)).filter(
      ([key, value]) => (said.has(key) || key.startsWith('x-')) && value !== undefined,
    ),
  )
}
function around(words: Described, itself: Described): Described {
  const all = Object.entries(words),
    from = Array.isArray(itself['type']) ? 0 : all.findIndex(([key]) => key === 'default' || key === 'readOnly')
  return { ...(from === -1 ? {} : Object.fromEntries(all.slice(from))), ...itself, ...words }
}
const most = (a: unknown, b: unknown): number => Math.max(typeof a === 'number' ? a : -Infinity, Number(b)),
  least = (a: unknown, b: unknown): number => Math.min(typeof a === 'number' ? a : Infinity, Number(b))
const limitOrder = [
  'type',
  'minLength',
  'minItems',
  'minimum',
  'exclusiveMinimum',
  'maxLength',
  'maxItems',
  'maximum',
  'exclusiveMaximum',
  'multipleOf',
  'format',
] as const

function limits(ast: SchemaAST.AST): Described {
  const out: Described = {},
    patterns: string[] = [],
    [small, big] = ast._tag === 'Arrays' ? ['minItems', 'maxItems'] : ['minLength', 'maxLength']
  for (const { id, by } of rulesOf(ast)) {
    if (id === 'isMinLength') out[small] = most(out[small], by['minLength'])
    if (id === 'isMaxLength') out[big] = least(out[big], by['maxLength'])
    if (id === 'isBetweenLength') {
      out[small] = most(out[small], by['minimum'])
      out[big] = least(out[big], by['maximum'])
    }
    if (id === 'isInt') {
      out['type'] = 'integer'
      out['minimum'] = most(out['minimum'], Number.MIN_SAFE_INTEGER)
      out['maximum'] = least(out['maximum'], Number.MAX_SAFE_INTEGER)
    }
    if (id === 'isGreaterThanOrEqualTo') out['minimum'] = most(out['minimum'], by['minimum'])
    if (id === 'isLessThanOrEqualTo') out['maximum'] = least(out['maximum'], by['maximum'])
    if (id === 'isGreaterThan') out['exclusiveMinimum'] = most(out['exclusiveMinimum'], by['exclusiveMinimum'])
    if (id === 'isLessThan') out['exclusiveMaximum'] = least(out['exclusiveMaximum'], by['exclusiveMaximum'])
    if (id === 'isMultipleOf') out['multipleOf'] = by['divisor']
    if (id === 'isPattern') patterns.push(String(by['source']))
    if (id === 'isStartingWith') out['format'] = 'starts_with'
    if (id === 'isStartingWith') patterns.push(`^${escaped(String(by['startsWith']))}.*`)
  }
  if (typeof out['exclusiveMinimum'] === 'number') {
    if (out['exclusiveMinimum'] >= most(undefined, out['minimum'] ?? -Infinity)) delete out['minimum']
    else delete out['exclusiveMinimum']
  }
  if (typeof out['exclusiveMaximum'] === 'number') {
    if (out['exclusiveMaximum'] <= least(undefined, out['maximum'] ?? Infinity)) delete out['maximum']
    else delete out['exclusiveMaximum']
  }
  const { format } = saidOf(ast)
  if (format !== undefined) out['format'] = format
  const [pattern, ...more] = new Set(patterns),
    ordered = Object.fromEntries(limitOrder.flatMap((key) => (key in out ? [[key, out[key]]] : [])))
  return pattern === undefined
    ? ordered
    : more.length === 0
      ? { ...ordered, pattern }
      : { ...ordered, allOf: [pattern, ...more].map((one) => ({ pattern: one })) }
}
function oneOf(choices: readonly Literal[]): Described {
  const kinds = new Set(choices.map((c) => typeof c))
  return { ...(kinds.size === 1 ? { type: [...kinds].join('') } : {}), enum: [...choices] }
}
function flatKinds(branches: readonly Described[]): Described {
  const kinds = branches.flatMap((b): readonly unknown[] => {
    const kind = Object.keys(b).length === 1 ? b['type'] : undefined
    return Array.isArray(kind) ? kind : [typeof kind === 'string' ? kind : undefined]
  })
  if (branches.length === 0 || kinds.includes(undefined)) return { anyOf: branches }
  const all = [...new Set(kinds)]
  return { type: all.length === 1 ? all[0] : all }
}

class Writing {
  readonly #side: Side
  readonly #root: SchemaAST.AST
  readonly #open = new Set<SchemaAST.AST>()
  readonly #names = new Map<SchemaAST.AST, string>()
  readonly defs: Record<string, Described> = {}
  readonly #change: Change
  constructor(root: SchemaAST.AST, side: Side, change: Change) {
    this.#change = change
    this.#root = root
    this.#side = side
  }
  of(ast: SchemaAST.AST): Described {
    const outer = outerOf(ast),
      hasDefault = Object.hasOwn(saidOf(ast), 'default')
    if (outer !== undefined && !hasDefault && this.#side === 'input' && !isRewritten(ast))
      return { ...this.of(outer), ...wordsOf(ast) }
    if (this.#open.has(ast)) return this.#again(ast)
    this.#open.add(ast)
    const itself = around(wordsOf(ast), this.#itself(ast)),
      own = this.#change(ast, itself)
    this.#open.delete(ast)
    const name = this.#names.get(ast)
    if (name === undefined || ast === this.#root) return own
    this.defs[name] = own
    return { $ref: `#/$defs/${name}` }
  }
  #again(ast: SchemaAST.AST): Described {
    if (ast === this.#root) return { $ref: '#' }
    const name = this.#names.get(ast) ?? `__schema${this.#names.size}`
    this.#names.set(ast, name)
    return { $ref: `#/$defs/${name}` }
  }
  #isAsked(ast: SchemaAST.AST): boolean {
    return (
      ast._tag === 'Unknown' ||
      (Object.hasOwn(saidOf(ast), 'default') ? this.#side === 'output' : !SchemaAST.isOptional(ast))
    )
  }
  #field(ast: SchemaAST.AST): Described {
    const inner = withoutUndefined(ast)
    return inner === ast ? this.of(ast) : { ...wordsOf(ast), ...this.of(inner), ...wordsOf(ast) }
  }
  #fields(ast: SchemaAST.Objects): Described {
    const required = ast.propertySignatures.filter(({ type }) => this.#isAsked(type)).map(({ name }) => String(name)),
      open = ast.indexSignatures.find(({ type }) => type._tag !== 'Never')
    if (ast.propertySignatures.length === 0 && open !== undefined && !isLoose(ast))
      return { type: 'object', propertyNames: this.of(open.parameter), additionalProperties: this.of(open.type) }
    return {
      type: 'object',
      properties: Object.fromEntries(ast.propertySignatures.map(({ name, type }) => [String(name), this.#field(type)])),
      ...(required.length === 0 ? {} : { required }),
      ...(isClosed(ast) || (open === undefined && this.#side === 'output') ? { additionalProperties: false } : {}),
      ...(open === undefined ? {} : { additionalProperties: this.of(open.type) }),
    }
  }
  #list(ast: SchemaAST.Arrays): Described {
    const [others] = ast.rest,
      prefixItems = ast.elements.map((e) => this.of(e)),
      count = ast.elements.length
    if (count === 0 && others !== undefined) return { ...limits(ast), type: 'array', items: this.of(others) }
    return {
      type: 'array',
      prefixItems,
      items: others === undefined ? false : this.of(others),
      minItems: count,
      ...(others === undefined ? { maxItems: count } : {}),
      ...limits(ast),
    }
  }
  #union(ast: SchemaAST.Union): Described {
    const inner = withoutUndefined(ast)
    if (inner !== ast) return this.of(inner)
    const branches = ast.types.map((one) => this.of(one))
    return ast.options?.mode === 'oneOf' ? { oneOf: branches } : flatKinds(branches)
  }
  #itself(ast: SchemaAST.AST): Described {
    if (ast._tag === 'Literal') return { type: typeof ast.literal, const: ast.literal }
    const choices = choicesOf(ast)
    if (choices !== undefined) return oneOf(choices)
    switch (ast._tag) {
      case 'String':
        return { type: 'string', ...limits(ast) }
      case 'Number':
        return { type: 'number', ...limits(ast) }
      case 'Boolean':
        return { type: 'boolean' }
      case 'Null':
        return { type: 'null' }
      case 'Never':
        return { not: {} }
      case 'Objects':
        return this.#fields(ast)
      case 'Arrays':
        return this.#list(ast)
      case 'Union':
        return this.#union(ast)
      case 'Suspend':
        return this.of(ast.thunk())
      case 'Any':
      case 'Unknown':
      case 'Undefined':
      case 'Void':
      case 'BigInt':
      case 'Symbol':
      case 'UniqueSymbol':
      case 'ObjectKeyword':
      case 'Enum':
      case 'TemplateLiteral':
      case 'Declaration':
        return {}
    }
  }
}
export function jsonSchema(
  schema: Schema.Constraint,
  side: Side = 'output',
  change: Change = (_ast, printed) => printed,
): Readonly<Record<string, unknown>> {
  const writing = new Writing(schema.ast, side, change),
    root = writing.of(schema.ast)
  return {
    $schema: 'https://json-schema.org/draft/2020-12/schema',
    ...root,
    ...(Object.keys(writing.defs).length === 0 ? {} : { $defs: writing.defs }),
  }
}
