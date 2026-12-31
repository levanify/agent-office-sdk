import * as Option from 'effect/Option'
import * as Schema from 'effect/Schema'
import * as SchemaAST from 'effect/SchemaAST'
import * as SchemaTransformation from 'effect/SchemaTransformation'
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
  type Rule,
} from './schema-parts.ts'

export type Path = readonly PropertyKey[]
export type Issue = { readonly path: Path; readonly goesOn?: true } & (
  | { readonly kind: 'type'; readonly wanted: string; readonly missing: boolean }
  | { readonly kind: 'says'; readonly text: string }
  | { readonly kind: 'unknown'; readonly keys: readonly string[] }
  | {
      readonly kind: 'none'
      readonly branches: readonly (readonly Issue[])[]
      readonly missing: boolean
      readonly names?: readonly unknown[]
    }
)
type Look = (value: unknown, path: Path) => readonly Issue[]
const quoted = (value: Literal): string => (typeof value === 'string' ? `"${value}"` : String(value))
const wrongType = (wanted: string, value: unknown, path: Path): readonly Issue[] => [
  { kind: 'type', wanted, missing: value === undefined, path },
]
const isRecord = Schema.is(
  Schema.Record(Schema.String, Schema.Unknown).check(Schema.makeFilter((value) => !Array.isArray(value))),
)

function within(ast: SchemaAST.AST, value: unknown): Option.Option<unknown> {
  const link = ast.encoding?.at(-1)
  if (link === undefined || !SchemaTransformation.isTransformation(link.transformation)) return Option.some(value)
  const turned = Schema.make<Schema.Codec<unknown>>(link.to).pipe(Schema.decodeTo(Schema.Unknown, link.transformation))
  return Schema.decodeUnknownOption(Schema.make<Schema.Codec<unknown>>(turned.ast))(value)
}
function limit({ id, by }: Rule, value: unknown): string | undefined {
  const [of, unit] =
    typeof value === 'string'
      ? (['string', ' characters'] as const)
      : Array.isArray(value)
        ? (['array', ' items'] as const)
        : (['number', ''] as const)
  const small = (sign: string, least: unknown): string =>
      `Too small: expected ${of} to have ${sign}${String(least)}${unit}`,
    big = (sign: string, most: unknown): string => `Too big: expected ${of} to have ${sign}${String(most)}${unit}`
  const { minLength, maxLength, minimum, maximum, exclusiveMinimum, exclusiveMaximum } = by
  switch (id) {
    case 'isBetweenLength':
      return lengthOf(value) < Number(minimum)
        ? small(minimum === maximum ? 'exactly ' : '>=', minimum)
        : big(minimum === maximum ? 'exactly ' : '<=', maximum)
    case 'isMinLength':
      return small('>=', minLength)
    case 'isMaxLength':
      return big('<=', maxLength)
    case 'isGreaterThanOrEqualTo':
      return small('>=', minimum).replace('to have', 'to be')
    case 'isGreaterThan':
      return small('>', exclusiveMinimum).replace('to have', 'to be')
    case 'isLessThanOrEqualTo':
      return big('<=', maximum).replace('to have', 'to be')
    case 'isLessThan':
      return big('<', exclusiveMaximum).replace('to have', 'to be')
    default:
      return undefined
  }
}
const lengthOf = (value: unknown): number => (typeof value === 'string' || Array.isArray(value) ? value.length : 0)
const longest = new Set(['isMaxLength', 'isBetweenLength'])
const ofLength = new Set(['isMinLength', 'isMaxLength', 'isBetweenLength'])
function broken(rule: Rule, value: unknown, path: Path): Issue {
  if (rule.id === 'isInt' && !Number.isInteger(value)) return { kind: 'type', wanted: 'int', missing: false, path }
  const { source, flags, startsWith, divisor } = rule.by
  const usual: string =
    limit(rule, value) ??
    (rule.id === 'isInt'
      ? Number(value) > 0
        ? `Too big: expected int to be <=${Number.MAX_SAFE_INTEGER}`
        : `Too small: expected int to be >=${Number.MIN_SAFE_INTEGER}`
      : rule.id === 'isPattern'
        ? `Invalid string: must match pattern /${String(source)}/${String(flags)}`
        : rule.id === 'isStartingWith'
          ? `Invalid string: must start with "${String(startsWith)}"`
          : rule.id === 'isMultipleOf'
            ? `Invalid number: must be a multiple of ${String(divisor)}`
            : 'Invalid input')
  return { kind: 'says', text: rule.message ?? usual, path, goesOn: true }
}
function afterRules(ast: SchemaAST.AST, value: unknown, path: Path, found: readonly Issue[]): readonly Issue[] {
  let all = found
  for (const rule of rulesOf(ast)) {
    if (rule.id === 'isFinite') continue
    const isAsked = ofLength.has(rule.id)
      ? typeof value === 'string' || Array.isArray(value)
      : all.every((i) => i.goesOn)
    if (isAsked && !rule.holds(value)) all = [...all, broken(rule, value, path)]
  }
  return all
}

function inFields(ast: SchemaAST.Objects, value: unknown, path: Path): readonly Issue[] {
  const known = new Set(ast.propertySignatures.map(({ name }) => name)),
    open = ast.indexSignatures.filter(({ type }) => type._tag !== 'Never')
  if (!isRecord(value))
    return wrongType(known.size === 0 && open.length > 0 && !isLoose(ast) ? 'record' : 'object', value, path)
  const extra = Object.keys(value).filter((key) => !known.has(key))
  const fields = ast.propertySignatures.flatMap(({ name, type }) =>
    !Object.hasOwn(value, name) && (SchemaAST.isOptional(type) || type._tag === 'Unknown')
      ? SchemaAST.isOptional(type)
        ? []
        : wrongType('nonoptional', undefined, [...path, name])
      : look(type)(value[String(name)], [...path, name]),
  )
  const rest = open.flatMap(({ parameter, type }) =>
    extra.flatMap((key): readonly Issue[] =>
      look(parameter)(key, []).length > 0
        ? [{ kind: 'says', text: 'Invalid key in record', path: [...path, key] }]
        : look(type)(value[key], [...path, key]),
    ),
  )
  return isClosed(ast) && extra.length > 0
    ? [...fields, { kind: 'unknown', keys: extra, path, goesOn: true }]
    : [...fields, ...rest]
}

function inList(ast: SchemaAST.Arrays, value: unknown, path: Path): readonly Issue[] {
  if (!Array.isArray(value)) return wrongType(ast.elements.length > 0 ? 'tuple' : 'array', value, path)
  const list: readonly unknown[] = value,
    { elements, rest } = ast,
    [others] = rest
  if (others === undefined && list.length < elements.length)
    return [{ kind: 'says', text: `Too small: expected array to have >=${elements.length} items`, path }]
  const long: readonly Issue[] =
    others === undefined && list.length > elements.length
      ? [{ kind: 'says', text: `Too big: expected array to have <=${elements.length} items`, path }]
      : []
  return [
    ...long,
    ...Array.from({ length: Math.max(list.length, elements.length) }, (_, i) => i).flatMap((i) => {
      const one = elements[i] ?? others
      return one === undefined ? [] : look(one)(list[i], [...path, i])
    }),
  ]
}

function byName(ast: SchemaAST.Union, value: unknown, path: Path): readonly Issue[] {
  if (!isRecord(value)) return wrongType('object', value, path)
  const by = saidOf(ast)['by'],
    field = typeof by === 'string' ? by : '',
    forms = ast.types.flatMap((one) => nameOf(one, field)),
    form = forms.find((f) => f.is.includes(value[field] ?? ''))
  return form === undefined
    ? [{ kind: 'none', branches: [], missing: false, names: forms.flatMap(({ is }) => is), path: [...path, field] }]
    : look(form.ast)(value, path)
}
interface Named {
  readonly is: readonly unknown[]
  readonly ast: SchemaAST.AST
}
const nameOf = (ast: SchemaAST.AST, field: string): readonly Named[] =>
  ast._tag === 'Union'
    ? ast.types.flatMap((one) => nameOf(one, field)).map(({ is }) => ({ is, ast }))
    : ast._tag !== 'Objects'
      ? []
      : ast.propertySignatures.flatMap(({ name, type }) => (name === field ? [{ is: choicesOf(type) ?? [], ast }] : []))
const isStopped = (ast: SchemaAST.AST | undefined, value: unknown): boolean => {
  const outer = ast === undefined || isRewritten(ast) ? undefined : outerOf(ast)
  return outer !== undefined && look(outer)(value, []).some(({ kind }) => kind !== 'unknown')
}
const withoutUnknown = (value: unknown, path: Path, keys: readonly string[]): unknown => {
  const [first, ...rest] = path
  if (first === undefined)
    return isRecord(value) ? Object.fromEntries(Object.entries(value).filter(([key]) => !keys.includes(key))) : value
  if (Array.isArray(value))
    return value.map((item: unknown, i) => (i === first ? withoutUnknown(item, rest, keys) : item))
  return isRecord(value)
    ? Object.fromEntries(
        Object.entries(value).map(([key, item]) => [key, key === first ? withoutUnknown(item, rest, keys) : item]),
      )
    : value
}
function inUnion(ast: SchemaAST.Union, value: unknown, path: Path): readonly Issue[] {
  const inner = withoutUndefined(ast)
  if (inner !== ast) return value === undefined ? [] : look(inner)(value, path)
  const [first, last, ...more] = ast.types
  if (first !== undefined && last?._tag === 'Null' && more.length === 0)
    return value === null ? [] : look(first)(value, path)
  if (ast.options?.mode === 'oneOf') return byName(ast, value, path)
  const branches = ast.types.map((one) => look(one)(value, [])),
    near = branches.filter((found, i) => found.every(({ goesOn }) => goesOn) && !isStopped(ast.types[i], value)),
    [only] = near.length === 1 ? near : branches
  if (branches.some((found) => found.length === 0)) return []
  if (only !== undefined && (near.length === 1 || branches.length === 1))
    return only.map((i) => ({ ...i, path: [...path, ...i.path] }))
  return [{ kind: 'none', branches, missing: value === undefined, path }]
}
const names = {
  String: 'string',
  Number: 'number',
  Boolean: 'boolean',
  BigInt: 'bigint',
  Symbol: 'symbol',
  Null: 'null',
  Undefined: 'undefined',
  Void: 'undefined',
  Never: 'never',
  ObjectKeyword: 'object',
} as const
const fitting: Readonly<Record<keyof typeof names, (value: unknown) => boolean>> = {
  String: (v) => typeof v === 'string',
  Number: Number.isFinite,
  Boolean: (v) => typeof v === 'boolean',
  BigInt: (v) => typeof v === 'bigint',
  Symbol: (v) => typeof v === 'symbol',
  Null: (v) => v === null,
  Undefined: (v) => v === undefined,
  Void: (v) => v === undefined,
  Never: () => false,
  ObjectKeyword: (v) => typeof v === 'object' && v !== null,
}
function itself(ast: SchemaAST.AST, value: unknown, path: Path): readonly Issue[] {
  const choices = choicesOf(ast)
  if (choices !== undefined)
    return choices.some((c) => c === value)
      ? []
      : [
          {
            kind: 'says',
            text:
              choices.length === 1
                ? `Invalid input: expected ${choices.map(quoted).join('')}`
                : `Invalid option: expected one of ${choices.map(quoted).join('|')}`,
            path,
          },
        ]
  switch (ast._tag) {
    case 'Any':
    case 'Unknown':
      return []
    case 'Objects':
      return inFields(ast, value, path)
    case 'Arrays':
      return inList(ast, value, path)
    case 'Union':
      return inUnion(ast, value, path)
    case 'Suspend':
      return look(ast.thunk())(value, path)
    case 'Declaration': {
      const { wanted, message } = saidOf(ast)
      if (Schema.is(Schema.make<Schema.Codec<unknown>>(ast))(value)) return []
      return typeof wanted === 'string'
        ? wrongType(wanted, value, path)
        : [{ kind: 'says', text: typeof message === 'string' ? message : 'Invalid input', path }]
    }
    case 'TemplateLiteral':
      return typeof value === 'string'
        ? Schema.is(Schema.make<Schema.Codec<unknown>>(ast))(value)
          ? []
          : [{ kind: 'says', text: 'Invalid input', path }]
        : wrongType('string', value, path)
    case 'Literal':
    case 'Enum':
    case 'UniqueSymbol':
      return [{ kind: 'says', text: 'Invalid input', path }]
    case 'String':
    case 'Number':
    case 'Boolean':
    case 'BigInt':
    case 'Symbol':
    case 'Null':
    case 'Undefined':
    case 'Void':
    case 'Never':
    case 'ObjectKeyword':
      return fitting[ast._tag](value) ? [] : wrongType(names[ast._tag], value, path)
  }
}
export const look =
  (ast: SchemaAST.AST): Look =>
  (value, path) => {
    const outer = outerOf(ast)
    if (outer === undefined) {
      const long = Array.isArray(value)
        ? rulesOf(ast).find(
            (rule) => longest.has(rule.id) && lengthOf(value) > Number(rule.by['maxLength'] ?? rule.by['maximum']),
          )
        : undefined
      return long === undefined
        ? afterRules(ast, value, path, itself(ast, value, path))
        : [{ kind: 'says', text: long.message ?? limit(long, value) ?? 'Invalid input', path }]
    }
    if (value === undefined && Object.hasOwn(saidOf(ast), 'default')) return []
    const before = look(outer)(value, [])
    if (before.length > 0) {
      const found = before.map((i) => ({ ...i, path: [...path, ...i.path] }))
      if (isRewritten(ast)) return afterRules(ast, value, path, found)
      if (before.some(({ kind }) => kind !== 'unknown')) return found
      return [
        ...found,
        ...look(ast)(
          before.reduce((at, i) => (i.kind === 'unknown' ? withoutUnknown(at, i.path, i.keys) : at), value),
          path,
        ),
      ]
    }
    const inner = within(ast, value)
    return Option.match(inner, {
      onNone: (): readonly Issue[] => [{ kind: 'says', text: 'Invalid input', path }],
      onSome: (v) => afterRules(ast, v, path, itself(ast, v, path)),
    })
  }
