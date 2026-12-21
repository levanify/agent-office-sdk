import { isRefusal, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { fieldId, type ContactValue } from '../model/contact.ts'
import { referenceIds } from '../model/reference.ts'
import { recordId, type BaseReader, type TableReader } from '../model/records.ts'

interface Target { readonly table: string; readonly record: string; readonly field: string; readonly id: string }
const name = z.string().min(1).max(1024).refine(value => value.isWellFormed())
const member = record({ id: z.string(), name, active: z.boolean() })
const asset = record({ id: z.string(), name, bytes: z.instanceof(Uint8Array).optional() })
export interface ResourceProvider {
  readonly member: (target: Target) => z.input<typeof member> | undefined
  readonly asset: (target: Target, part: 'reference' | 'content' | 'thumbnail') => z.input<typeof asset> | undefined
}
type Table = (key: string) => TableReader | Refusal
interface Selection { readonly table: string; readonly record: string; readonly field: string; readonly display: string | null }
export interface FileData { readonly id: string; readonly name: string; readonly bytes: Uint8Array }
const denied = () => refuse('not_allowed', 'Choose an accessible record and a permitted resource')

function person(provider: ResourceProvider | undefined, target: Target) {
  const result = member.safeParse(provider?.member(target))
  return result.success && result.data.id === target.id ? result.data : undefined
}
function file(provider: ResourceProvider | undefined, target: Target, part: 'content' | 'thumbnail'): FileData | undefined {
  const result = asset.safeParse(provider?.asset(target, part))
  if (!result.success || result.data.id !== target.id || result.data.bytes === undefined) return undefined
  return { id: result.data.id, name: result.data.name, bytes: new Uint8Array(result.data.bytes) }
}
export function checkReferences(base: BaseReader, provider: ResourceProvider | undefined, changes: readonly Selection[]) {
  const selected: { readonly kind: 'file' | 'person'; readonly target: Target }[] = []
  for (const { table, record, field, display } of changes) {
    const found = Array.from(base.tables.values()).find(t => t.definition.id === table)
    const spec = found?.definition.fields.find(f => f.id === field)
    if (spec?.kind !== 'person' && spec?.kind !== 'file') continue
    const ids = referenceIds(spec.kind, display)
    if (ids === undefined) return refuse('invalid', 'Use up to 64 distinct resource IDs')
    for (const id of ids) selected.push({ kind: spec.kind, target: { table, record, field, id } })
  }
  for (const { kind, target } of selected) {
    if (kind === 'person') {
      if (!person(provider, target)?.active) return denied()
    } else {
      const result = asset.safeParse(provider?.asset(target, 'reference'))
      if (!result.success || result.data.id !== target.id) return denied()
    }
  }
  return undefined
}

function assigned(table: TableReader, row: string, field: string, kind: 'person' | 'file') {
  const id = recordId.safeParse(row)
  if (!id.success) return undefined
  const spec = table.definition.fields.find(f => f.id === field)
  const cell = table.rows.get(id.data)?.values.find(v => v.field === field)
  return spec?.kind === kind && cell !== undefined ? referenceIds(kind, cell.display) : undefined
}

export interface Card { readonly id: string; readonly cells: readonly ContactValue[]; readonly cover: FileData | undefined }
const columns = z.array(fieldId).min(1).readonly()
const rows = z.array(recordId).max(500).readonly()

export function resources(current: Table, provider: ResourceProvider | undefined) {
  return {
    members: (table: string, record: string, field: string) => {
      const data = current(table)
      if (isRefusal(data)) return data
      const ids = assigned(data, record, field, 'person')
      if (ids === undefined) return denied()
      const result: z.output<typeof member>[] = []
      for (const id of ids) {
        const resolved = person(provider, { table, record, field, id })
        if (resolved === undefined) return denied()
        result.push(resolved)
      }
      return result
    },
    download: (table: string, record: string, field: string, id: string) => {
      const data = current(table)
      if (isRefusal(data)) return data
      if (!assigned(data, record, field, 'file')?.includes(id)) return denied()
      return file(provider, { table, record, field, id }, 'content') ?? denied()
    },
    gallery: (table: string, input: readonly string[], field: string, fields: readonly string[]): readonly Card[] | Refusal => {
      const data = current(table)
      if (isRefusal(data)) return data
      const selected = rows.safeParse(input), keys = columns.safeParse(fields)
      if (!selected.success || !keys.success || new Set(input).size !== input.length || new Set(fields).size !== fields.length) {
        return refuse('invalid', 'Select up to 500 distinct rows and distinct fields')
      }
      if (!data.definition.fields.some(f => f.id === field && f.kind === 'file') ||
        keys.data.some(id => !data.definition.fields.some(f => f.id === id)) || selected.data.some(id => !data.rows.has(id))) return denied()
      const cards: Card[] = []
      for (const record of selected.data) {
        const row = data.rows.get(record)
        if (row === undefined) return denied()
        const parsed = data.schema.row(row.values)
        if (isRefusal(parsed)) return parsed
        const cells = new Map(parsed.map(c => [c.field, c]))
        const id = assigned(data, record, field, 'file')?.at(0)
        const cover = id === undefined ? undefined : file(provider, { table, record, field, id }, 'thumbnail')
        cards.push({ id: record, cover, cells: keys.data.flatMap(key => cells.get(key) ?? []) })
      }
      return cards
    },
  }
}
