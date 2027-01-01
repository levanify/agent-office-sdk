import { Schema } from 'effect'
import { madeFirst } from '@office/core'

export type Value = string | number | boolean | null | Date | Uint8Array | readonly string[] | readonly number[]
export interface Given<Name extends string> {
  readonly name: Name
}
export interface Query<Name extends string> {
  readonly text: string
  readonly names: readonly Name[]
}
export interface Ask<Name extends string, Row> {
  readonly gives: Schema.Codec<Row, unknown>
  readonly run: Query<Name>
}
export interface Tell<Name extends string> {
  readonly run: Query<Name>
}
export type Values<Name extends string> = { readonly [K in Name]: Value }
interface Listed {
  readonly gives?: Schema.Codec<unknown, unknown>
  readonly run: Query<string>
}
export interface Table<Queries extends { readonly [name: string]: Listed }> {
  readonly uses: readonly string[]
  readonly queries: Queries
}

export const count = madeFirst(Number, Schema.Finite)
export const countOrNull = Schema.Union([Schema.Null, count])
export const given = <const Name extends string>(name: Name): Given<Name> => Object.freeze({ name })
export const sql = <const G extends readonly Given<string>[]>(
  parts: TemplateStringsArray,
  ...values: G
): Query<G[number]['name']> => {
  const names: G[number]['name'][] = []
  let text = parts[0] ?? ''
  for (const [i, value] of values.entries()) {
    if (!names.includes(value.name)) names.push(value.name)
    text += `$${names.indexOf(value.name) + 1}${parts[i + 1] ?? ''}`
  }
  return Object.freeze({ text: text.replace(/\s+/g, ' ').trim(), names: Object.freeze(names) })
}
export const defineTable = <const Queries extends { readonly [name: string]: Listed }>(
  table: string,
  queries: Queries,
): Queries & Table<Queries> => Object.freeze({ ...queries, uses: [table], queries: Object.freeze(queries) })
export const defineTogether = <const Queries extends { readonly [name: string]: Listed }>(
  tables: readonly string[],
  queries: Queries,
): Queries & Table<Queries> => Object.freeze({ ...queries, uses: tables, queries: Object.freeze(queries) })
