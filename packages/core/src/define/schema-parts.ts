import * as Schema from 'effect/Schema'
import type * as SchemaAST from 'effect/SchemaAST'
import { address } from './formats.ts'

export interface Rule {
  readonly id: string
  readonly by: Readonly<Record<string, unknown>>
  readonly message: string | undefined
  readonly holds: (value: unknown) => boolean
}
const plain = (value: unknown): Readonly<Record<string, unknown>> =>
  typeof value === 'object' && value !== null ? Object.fromEntries(Object.entries(value)) : {}
const flat = (check: SchemaAST.Check<unknown>): readonly SchemaAST.Filter<unknown>[] =>
  check._tag === 'Filter' ? [check] : check.checks.flatMap(flat)
const ruleOf = (ast: SchemaAST.AST, filter: SchemaAST.Filter<unknown>): Rule => {
  const { representation, message } = plain(filter.annotations),
    { id, payload } = plain(representation)
  return {
    id: typeof id === 'string' ? id.replace('effect/schema/', '') : 'own',
    by: plain(payload),
    message: typeof message === 'string' ? message : undefined,
    holds: (value) => filter.run(value, ast, {}) === undefined,
  }
}
export const rulesOf = (ast: SchemaAST.AST): readonly Rule[] =>
  (ast.checks ?? []).flatMap(flat).map((filter) => ruleOf(ast, filter))
export const saidOf = (ast: SchemaAST.AST): Readonly<Record<string, unknown>> => ({
  ...ast.annotations,
  ...Object.fromEntries((ast.checks ?? []).flatMap((check) => Object.entries(plain(check.annotations)))),
})

export type Literal = string | number | boolean | bigint
export function choicesOf(ast: SchemaAST.AST): readonly Literal[] | undefined {
  if (ast._tag === 'Literal') return [ast.literal]
  if (ast._tag !== 'Union' || ast.types.length === 0 || ast.options?.mode === 'oneOf') return undefined
  const all = ast.types.flatMap((one) => (one._tag === 'Literal' ? [one.literal] : []))
  return all.length === ast.types.length ? all : undefined
}
export const withoutUndefined = (ast: SchemaAST.AST): SchemaAST.AST => {
  if (ast._tag !== 'Union') return ast
  const [first, last, ...more] = ast.types
  return first !== undefined && last?._tag === 'Undefined' && more.length === 0 ? first : ast
}
export const isClosed = (ast: SchemaAST.Objects): boolean =>
  ast.indexSignatures.length > 0 && ast.indexSignatures.every(({ type }) => type._tag === 'Never')
const rewriting: ReadonlySet<unknown> = new Set(
  [Schema.Trim.ast, address().ast].map((ast) => ast.encoding?.at(-1)?.transformation),
)
export const isRewritten = (ast: SchemaAST.AST): boolean => rewriting.has(ast.encoding?.at(-1)?.transformation)
export const outerOf = (ast: SchemaAST.AST): SchemaAST.AST | undefined => ast.encoding?.at(-1)?.to
export const fieldNames = ({ ast }: Schema.Constraint): readonly string[] =>
  ast._tag === 'Objects' ? ast.propertySignatures.map(({ name }) => String(name)) : []
export const isLoose = ({ indexSignatures: [first] }: SchemaAST.Objects): boolean =>
  first !== undefined && saidOf(first.type)['loose'] === true
