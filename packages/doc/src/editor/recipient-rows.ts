import type { Slot, SlotValue } from '../model/slots.ts'
import type { Values } from '../model/template-fill.ts'
import { fieldsOf, type Template } from '../model/template-slots.ts'
import { numberIn } from './panel-fields.tsx'

export interface Recipients {
  readonly columns: readonly string[]
  readonly rows: readonly { readonly cells: readonly string[]; readonly values: Values }[]
  readonly problem?: string
}
interface Column {
  readonly slot: Slot
  readonly section?: string
}
type Fields = Record<string, SlotValue>
interface Read {
  readonly cells: readonly string[]
  readonly own: Readonly<Fields>
  readonly items: readonly (readonly [string, Readonly<Fields>])[]
}
const most = 500
function cellsIn(text: string): readonly (readonly string[])[] {
  const separator = (text.split('\n', 1)[0] ?? '').includes('\t') ? '\t' : ',',
    lines: string[][] = [[]]
  let cell = '',
    quoted = false
  const end = (): void => {
    lines.at(-1)?.push(cell.trim())
    cell = ''
  }
  for (let i = 0; i < text.length; i++) {
    const sign = text[i] ?? ''
    if (quoted && sign === '"' && text[i + 1] === '"') {
      cell += sign
      i++
    } else if (sign === '"' && (quoted || cell === '')) quoted = !quoted
    else if (quoted) cell += sign
    else if (sign === separator) end()
    else if (sign === '\n') {
      end()
      lines.push([])
    } else if (sign !== '\r') cell += sign
  }
  end()
  return lines.filter((line) => line.some((one) => one !== ''))
}
function columnOf(name: string, { slots, sections }: Template): Column | undefined {
  const own = slots.find((s) => s.within === undefined && s.slot.name === name)
  if (own !== undefined) return { slot: own.slot }
  for (const section of sections)
    for (const { slot } of fieldsOf(section))
      if (`${section.name}.${slot.name}` === name) return { slot, section: section.name }
  return undefined
}
const valued = ({ type }: Slot, text: string): SlotValue => (type === 'number' ? (numberIn(text) ?? text) : text)
export function recipientsIn(text: string, template: Template): Recipients {
  const [columns = [], ...lines] = cellsIn(text),
    known = columns.map((name) => columnOf(name, template)),
    unknown = columns.find((_, i) => known[i] === undefined),
    twice = columns.find((name, i) => columns.indexOf(name) !== i)
  if (unknown !== undefined)
    return { columns, rows: [], problem: `This document has no slot "${unknown}". Name the slots in the first row` }
  if (twice !== undefined) return { columns, rows: [], problem: `Two columns are called "${twice}"` }
  const listed = [...new Set(known.flatMap((c) => (c?.section === undefined ? [] : [c.section])))],
    rows: Read[] = []
  for (const cells of lines) {
    const own: Fields = {},
      added = new Map<string, Fields>()
    let isNew = false
    for (const [i, column] of known.entries()) {
      const cell = cells[i] ?? ''
      if (column === undefined) continue
      const { slot, section } = column
      if (section === undefined) {
        if (cell !== '') isNew = true
        if (cell !== '' || slot.optional) own[slot.name] = cell === '' ? null : valued(slot, cell)
      } else if (cell !== '') added.set(section, { ...added.get(section), [slot.name]: valued(slot, cell) })
    }
    const before = rows.at(-1)
    if (isNew || before === undefined) rows.push({ cells, own, items: [...added] })
    else rows[rows.length - 1] = { ...before, items: [...before.items, ...added] }
  }
  return {
    columns,
    rows: rows.map(({ cells, own, items }) => {
      const lists = listed.map((name): readonly [string, readonly Fields[]] => [
        name,
        items.flatMap(([of, fields]) => (of === name ? [fields] : [])),
      ])
      return { cells, values: { ...own, ...Object.fromEntries(lists) } }
    }),
    ...(rows.length > most ? { problem: `Merge up to ${most} recipients at once` } : {}),
  }
}
