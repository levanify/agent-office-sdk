import { taking, isRefusal, refuse } from '@office/core'
import { compareText } from '@office/draw'
import { child, childrenOf, elementsOf, everyElement, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { DocReader } from './doc.ts'
import { paragraphsIn, rowsOf } from './flow.ts'
import { mapRows } from './table-changes.ts'
import { columnCount, seatsOf, type Seat } from './table-grid.ts'
import type { Invalid } from './targets.ts'
import { switchOf, isOn } from './tree.ts'

export const TableSort = taking({
  columns: Schema.Array(
    taking({
      column: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(63)).annotate({
        description: 'One-based column number',
      }),
      direction: Schema.Literals(['ascending', 'descending']),
      type: Schema.optional(
        Schema.Literals(['auto', 'number', 'text']).annotate({
          description: 'Auto orders numbers before words. Blank keys always come last. Number refuses words.',
        }),
      ),
    }),
  )
    .check(Schema.isMinLength(1), Schema.isMaxLength(63))
    .annotate({
      description: 'Order by these columns in priority order. Preserve ties and move vertically merged rows together.',
    }),
  locale: Schema.optional(
    Schema.Literals(['en-US', 'de-DE', 'fr-FR']).annotate({ description: 'Numeric punctuation, default en-US' }),
  ),
  header: Schema.optional(
    Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(32767)).annotate({
      description: 'Protect this many leading rows, including repeated and styled headings. Marked totals stay last.',
    }),
  ),
}).annotate({ description: 'Sort complete rows without other layout options. Use the first row in each merged group.' })
export type TableSort = typeof TableSort.Type
type Order = TableSort['columns'][number]
interface Decimal {
  readonly sign: number
  readonly power: number
  readonly significant: string
}
type Value = string | Decimal | undefined

function decimal(source: string, locale: TableSort['locale']): Decimal | undefined {
  const percent = source.endsWith('%'),
    signed = percent ? source.slice(0, -1).trimEnd() : source
  const negative = /^[-−]/.test(signed),
    value = /^[+−-]/.test(signed) ? signed.slice(1) : signed
  const comma = locale === 'de-DE' || locale === 'fr-FR'
  const [whole = '', fraction, extra] = value.split(comma ? ',' : '.')
  if (extra !== undefined || (fraction !== undefined && !/^\d+$/.test(fraction))) return undefined
  const group = locale === 'de-DE' ? '.' : locale === 'fr-FR' ? ' ' : ','
  const groups = (locale === 'fr-FR' ? whole.replaceAll(/[\u00a0\u202f]/g, ' ') : whole).split(group)
  if (
    groups.length === 1
      ? !/^\d+$/.test(whole) && !(whole === '' && fraction !== undefined)
      : !/^\d{1,3}$/.test(groups[0] ?? '') || groups.slice(1).some((s) => !/^\d{3}$/.test(s))
  )
    return undefined
  const digits = (groups.join('') + (fraction ?? '')).replace(/^0+/, '')
  if (digits === '') return { sign: 0, power: 0, significant: '' }
  let end = digits.length
  while (digits[end - 1] === '0') end--
  return {
    sign: negative ? -1 : 1,
    power: digits.length - (fraction?.length ?? 0) - (percent ? 2 : 0),
    significant: digits.slice(0, end),
  }
}
function compare(a: Value, b: Value, order: Order): number {
  if (a === undefined || b === undefined) return a === b ? 0 : a === undefined ? 1 : -1
  const direction = order.direction === 'ascending' ? 1 : -1
  if (typeof a === 'string') return typeof b === 'string' ? direction * compareText(a, b) : 1
  if (typeof b === 'string') return -1
  const digits = a.significant === b.significant ? 0 : a.significant < b.significant ? -1 : 1
  if (a.sign !== b.sign) return direction * (a.sign - b.sign)
  return direction * a.sign * (a.power === b.power ? digits : a.power - b.power)
}
function keys(doc: DocReader, seats: readonly Seat[], sort: TableSort): Value[] | Invalid {
  const result: Value[] = []
  for (const key of sort.columns) {
    const target = seats.find((s) => s.column < key.column && s.column + s.wide >= key.column)
    const text =
      target === undefined
        ? ''
        : [...paragraphsIn(elementsOf(target.cell))]
            .map((p) => doc.inline(p).text)
            .join('\n')
            .trim()
    if (text === '') {
      result.push(undefined)
      continue
    }
    const value = key.type === 'text' ? undefined : decimal(text, sort.locale)
    if (value === undefined && key.type === 'number')
      return refuse('invalid', 'Column ' + key.column + ' contains a value outside the selected number format')
    result.push(value ?? text)
  }
  return result
}
function crossesRow(row: Element): boolean {
  const ranges = new Set<string>()
  let fields = 0
  for (const node of everyElement(row)) {
    if (node.name === 'w:fldChar') {
      const kind = node.attributes['w:fldCharType']
      if (kind === 'begin') fields++
      if (kind === 'end' && --fields < 0) return true
    }
    const pair = /^w:(bookmark|commentRange|perm|moveFromRange|moveToRange)(Start|End)$/.exec(node.name)
    if (pair === null) continue
    const key = pair[1] + '/' + node.attributes['w:id']
    if (pair[2] === 'Start') ranges.add(key)
    else if (!ranges.delete(key)) return true
  }
  return fields !== 0 || ranges.size !== 0
}
interface Group {
  readonly rows: readonly Element[]
  readonly values: readonly Value[]
}
export function sortedTable(doc: DocReader, table: Element, sort: TableSort): Element | Invalid {
  const rows = rowsOf(table),
    width = columnCount(table),
    columns = sort.columns.map((x) => x.column)
  if (columns.some((c) => c > width) || new Set(columns).size !== columns.length)
    return refuse('invalid', 'Choose distinct columns in this table')
  if (childrenOf(table, 'w:tr').length !== rows.length)
    return refuse('invalid', 'Sorting would move rows across a content control')
  const look = child(child(table, 'w:tblPr'), 'w:tblLook')?.attributes
  const flag = (name: string, mask: number): boolean => {
    const value = look?.[name]
    return value === undefined ? (Number.parseInt(look?.['w:val'] ?? '0', 16) & mask) !== 0 : isOn(value)
  }
  const repeated = rows.findLastIndex((row) => switchOf(child(row, 'w:trPr'), 'w:tblHeader') === true) + 1
  const minimum = Math.max(repeated, flag('w:firstRow', 0x20) ? 1 : 0)
  const start = sort.header ?? minimum,
    end = rows.length - (flag('w:lastRow', 0x40) ? 1 : 0)
  if (start < minimum || start >= end)
    return refuse('invalid', 'Keep all table headings and leave at least one data row')
  const groups: Group[] = []
  let members: Element[] = []
  for (const [i, row] of rows.entries()) {
    if (i < start || i > end) continue
    const seats = seatsOf(row, i),
      continues = seats.some((s) => s.merge === 'goes-on')
    if ((i === start || i === end) && continues)
      return refuse('invalid', 'Sorting would split a merged heading or total')
    if (i === end) break
    if (crossesRow(row)) return refuse('invalid', 'Sorting would separate a field or range across rows')
    if (continues) {
      members.push(row)
      continue
    }
    const values = keys(doc, seats, sort)
    if (isRefusal(values)) return values
    members = [row]
    groups.push({ rows: members, values })
  }
  groups.sort((left, right) => {
    for (const [index, order] of sort.columns.entries()) {
      const gap = compare(left.values[index], right.values[index], order)
      if (gap !== 0) return gap
    }
    return 0
  })
  const sorted = groups.flatMap((g) => g.rows)
  return mapRows(table, (row, i) => [sorted[i - start] ?? row])
}
