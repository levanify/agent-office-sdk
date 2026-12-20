import { isRefusal, lastingId, lastingText, listOf, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { assignment, contactSchema, fields, type ContactSchema } from './contact.ts'

export const tableId = lastingId('Table', 't_')
export const recordId = lastingId('Record', 'r_')
export const tableLabel = lastingText('TableLabel', 256, /\S/)
export const definition = record({ id: tableId, label: tableLabel, fields })
export const rowData = record({ id: recordId, values: listOf(assignment) })
export type Definition = z.output<typeof definition>
export type Row = z.output<typeof rowData>
export interface TableReader {
  readonly definition: Definition
  readonly schema: ContactSchema
  readonly rows: ReadonlyMap<Row['id'], Row>
}
export interface Table extends TableReader { readonly rows: Map<Row['id'], Row> }
export interface BaseReader { readonly title: string; readonly tables: ReadonlyMap<Definition['id'], TableReader> }
export interface Base extends BaseReader { readonly tables: Map<Definition['id'], Table> }

export function emptyTable(spec: Definition): Table {
  const schema = contactSchema(spec.fields)
  if (isRefusal(schema)) throw new Error(schema.message)
  return { definition: spec, schema, rows: new Map() }
}

export function validateRow(schema: ContactSchema, row: Row): Refusal<'invalid'> | undefined {
  if (row.values.length !== schema.fields.length || row.values.some((v, index) => v.field !== schema.fields[index]?.id)) {
    return refuse('invalid', 'Supply one value per field in schema order')
  }
  const values = schema.row(row.values)
  return isRefusal(values) ? refuse('invalid', values.message) : undefined
}

export function ordered(rows: ReadonlyMap<Row['id'], Row>): readonly Row[] {
  return Array.from(rows.values()).sort((a, b) => a.id < b.id ? -1 : a.id > b.id ? 1 : 0)
}
