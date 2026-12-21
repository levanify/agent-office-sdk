import { atLeast, isRefusal, listOf, record, refuse, roles, type Refusal, type Role, type SessionEvent } from '@office/core'
import { bytesOfText } from '@office/ooxml'
import { z } from 'zod'
import type { Binding } from '../model/binding.ts'
import { ancestry, scene, type BoardReader, type FrameId } from '../model/frame.ts'
import { objectId } from '../model/spatial-index.ts'

const scalar = z.union([z.string(), z.number(), z.boolean(), z.null()])
const rowId = z.string().regex(/^r_[a-zA-Z0-9]+$/)
const cell = record({ field: z.string(), kind: z.string(), display: z.string().nullable(), value: scalar })
const row = record({ id: rowId, cells: listOf(cell) })
const group = record({ key: scalar, count: z.int().nonnegative(), seconds: z.int().nonnegative(), ids: listOf(rowId) })
const projection = record({ revision: z.int().nonnegative(), rows: listOf(row), groups: listOf(group) })
const selection = z.array(objectId).min(1)
const denied = () => refuse('not_allowed', 'Choose an authorized visible board frame and record view')
const stale = () => refuse('changed_since', 'Refresh the board and its record view')

interface Session { readonly reader: BoardReader | undefined; readonly revision: number }
interface Filter { readonly field: string; readonly equals: z.output<typeof scalar> }
interface Columns {
  readonly group: string
  readonly order: string
  readonly measure: string | null
  readonly fields: readonly string[]
}
export interface RecordSource {
  readonly cards: (table: string, columns: Columns, filter?: Filter) => z.output<typeof projection> | Refusal
  readonly kanban: (table: string, group: string, order: string) => {
    readonly move: (revision: number, id: string, target: string | null, position: number) => SessionEvent | Refusal | undefined
  }
}

function project(child: RecordSource, binding: Binding, filter?: Filter) {
  const { table, group, order, fields, measure } = binding
  const data = child.cards(table, { group, order, fields, measure }, filter)
  if (isRefusal(data)) return data
  const result = projection.safeParse(data)
  if (!result.success || result.data.rows.some(row => row.cells.length !== fields.length ||
    row.cells.some((cell, index) => cell.field !== fields[index]))) return denied()
  return result.data
}

function quote(value: string) {
  return /[",\r\n]/.test(value) ? '"' + value.replaceAll('"', '""') + '"' : value
}

export function embedded(session: Session, role: () => Role | undefined, lookup: (source: string) => RecordSource | undefined) {
  function permitted(write: boolean) {
    const current = role()
    return current !== undefined && roles.includes(current) && (!write || atLeast(current, 'editor'))
  }
  function resolve(id: string, write: boolean) {
    const key = objectId.safeParse(id)
    if (!permitted(write) || session.reader === undefined || !key.success) return denied()
    const chain = ancestry(session.reader, key.data)
    if (isRefusal(chain) || chain.some(item => item.hidden)) return denied()
    if (write && chain.some(item => item.locked)) return refuse('locked', 'Unlock the frame before moving a card')
    const binding = chain.at(-1)?.binding
    if (binding === undefined) return denied()
    const child = lookup(binding.source)
    return child === undefined ? denied() : { child, binding }
  }
  return Object.freeze({
    read: (id: string, filter?: Filter) => {
      const view = resolve(id, false)
      return isRefusal(view) ? view : project(view.child, view.binding, filter)
    },
    move: (id: string, boardRevision: number, revision: number, record: string, target: string | null, position: number) => {
      if (session.revision !== boardRevision) return stale()
      const view = resolve(id, true)
      if (isRefusal(view)) return view
      const { child, binding } = view
      const data = project(child, binding)
      if (isRefusal(data)) return data
      if (data.revision !== revision) return stale()
      if (!data.rows.some(row => row.id === record)) return denied()
      return child.kanban(binding.table, binding.group, binding.order).move(revision, record, target, position)
    },
    csv: (input: readonly string[]) => {
      const parsed = selection.safeParse(input)
      if (!parsed.success || new Set(parsed.data).size !== input.length) return refuse('invalid', 'Choose distinct frames')
      if (!permitted(false) || session.reader === undefined) return denied()
      const selected = new Set(parsed.data), hidden = new Set<FrameId>()
      const items = scene(session.reader).filter(item => {
        if (item.hidden || (item.parent !== null && hidden.has(item.parent))) hidden.add(item.id)
        return selected.has(item.id) && !hidden.has(item.id) && item.paint !== null
      })
      if (items.length !== selected.size) return denied()
      items.sort((a, b) => a.y === b.y ? a.x - b.x : a.y - b.y)
      const lines = ['frame,record,field,text']
      for (const item of items) {
        lines.push(item.id + ',,,' + quote(item.label))
        if (item.binding === undefined) continue
        const child = lookup(item.binding.source)
        if (child === undefined) return denied()
        const data = project(child, item.binding)
        if (isRefusal(data)) return data
        for (const row of data.rows) {
          for (const cell of row.cells) lines.push([item.id, row.id, cell.field, quote(cell.display ?? '')].join(','))
        }
      }
      const text = lines.join('\r\n') + '\r\n'
      return text.isWellFormed() ? bytesOfText(text) : refuse('invalid', 'Choose well-formed Unicode text')
    },
  })
}
