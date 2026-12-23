import { childrenOf, element, elementsOf, type Element } from '@office/ooxml'
import { setting, twips } from '../model/tree.ts'
import { borders, length, shade } from './odt-looks.ts'
import { badOdt } from './odt-package.ts'
import type { OdtScope } from './odt-styles.ts'

const mostColumns = 63
export function repeats(e: Element, name: string, most: number): number {
  const said = e.attributes[name]
  if (said === undefined) return 1
  const count = Number(said)
  if (!/^\d{1,9}$/.test(said) || count < 1 || count > most) badOdt('An invalid repeat or span exceeds the table limits')
  return count
}
const columnGroups: ReadonlySet<string> = new Set([
  'table:table-columns',
  'table:table-header-columns',
  'table:table-column-group',
])
function* columnsIn(table: Element): Generator<Element> {
  for (const e of elementsOf(table)) {
    if (e.name === 'table:table-column') yield e
    else if (columnGroups.has(e.name)) yield* columnsIn(e)
  }
}
interface OdtRow {
  readonly row: Element
  readonly heading: boolean
}
function* rowsIn(table: Element, heading = false): Generator<OdtRow> {
  for (const e of elementsOf(table)) {
    if (e.name === 'table:table-row') yield { row: e, heading }
    else if (e.name === 'table:table-header-rows') yield* rowsIn(e, true)
    else if (e.name === 'table:table-rows' || e.name === 'table:table-row-group') yield* rowsIn(e, heading)
  }
}
interface Spanning {
  readonly wide: number
  readonly look: readonly Element[]
  readonly left: number
}
export interface TableHost {
  readonly scope: OdtScope
  readonly spend: () => void
  readonly copies: (source: Element, times: number) => void
  readonly blocks: (cell: Element, room: number) => readonly Element[]
}
export function readOdtTable(table: Element, room: number, { scope, spend, copies, blocks }: TableHost): Element {
  const widths: (number | undefined)[] = []
  for (const column of columnsIn(table)) {
    const count = repeats(column, 'table:number-columns-repeated', mostColumns)
    const wide = length(
      scope.properties('table-column', column.attributes['table:style-name'], 'table-column')['style:column-width'],
    )
    for (let i = 0; i < count; i++) widths.push(wide)
    if (widths.length > mostColumns) badOdt('A table has more than 63 columns')
  }
  if (widths.length === 0) badOdt('A table has no columns')
  const known = widths.reduce<number>((sum, w) => sum + (w ?? 0), 0),
    unknown = widths.filter((w) => w === undefined).length,
    share = Math.max(12, (room - known) / Math.max(1, unknown)),
    sizes = widths.map((w) => Math.max(1, w ?? share)),
    total = sizes.reduce((a, b) => a + b, 0),
    across = (from: number, wide: number): number => sizes.slice(from, from + wide).reduce((a, b) => a + b, 0)
  const active: (Spanning | undefined)[] = widths.map(() => undefined)
  const rows: Element[] = []
  const properties = (from: number, wide: number, merge: Element | undefined, look: readonly Element[]): Element =>
    element('w:tcPr', {}, [
      element('w:tcW', { 'w:w': twips(across(from, wide)), 'w:type': 'dxa' }),
      wide === 1 ? undefined : setting('w:gridSpan', wide),
      merge,
      ...look,
    ])
  const lookOf = (cell: Element): readonly Element[] => {
    const look = scope.properties('table-cell', cell.attributes['table:style-name'], 'table-cell')
    const edge = ['top', 'left', 'bottom', 'right'].flatMap((side) => {
      const wide = length(look[`fo:padding-${side}`] ?? look['fo:padding'])
      return wide === undefined ? [] : [element(`w:${side}`, { 'w:w': twips(Math.max(0, wide)), 'w:type': 'dxa' })]
    })
    const lines = borders(look, 'w:tcBorders'),
      back = look['fo:background-color'],
      stands = look['style:vertical-align']
    return [
      ...(lines === undefined ? [] : [lines]),
      ...(back === undefined ? [] : [shade(back)]),
      ...(edge.length === 0 ? [] : [element('w:tcMar', {}, edge)]),
      ...(stands === 'middle' || stands === 'bottom'
        ? [setting('w:vAlign', stands === 'middle' ? 'center' : 'bottom')]
        : []),
    ]
  }
  const rowOf = (source: Element, heading: boolean): Element => {
    const slots: Element[] = []
    for (const cell of elementsOf(source)) {
      if (cell.name !== 'table:table-cell' && cell.name !== 'table:covered-table-cell') continue
      const count = repeats(cell, 'table:number-columns-repeated', mostColumns)
      copies(cell, count - 1)
      for (let i = 0; i < count; i++) slots.push(cell)
      if (slots.length > widths.length) badOdt('A row is wider than its table')
    }
    const cells: Element[] = []
    for (let column = 0; column < widths.length;) {
      spend()
      const above = active[column]
      if (above !== undefined) {
        cells.push(
          element('w:tc', {}, [properties(column, above.wide, element('w:vMerge'), above.look), element('w:p')]),
        )
        active[column] = above.left === 1 ? undefined : { ...above, left: above.left - 1 }
        column += above.wide
        continue
      }
      const cell = slots[column],
        isOwn = cell?.name === 'table:table-cell',
        blocked = active.findIndex((a, i) => i > column && a !== undefined),
        most = (blocked < 0 ? widths.length : blocked) - column,
        wide = isOwn ? Math.min(most, repeats(cell, 'table:number-columns-spanned', mostColumns)) : 1,
        tall = isOwn ? repeats(cell, 'table:number-rows-spanned', 1_000_000) : 1,
        look = isOwn ? lookOf(cell) : []
      if (tall > 1) active[column] = { wide, look, left: tall - 1 }
      const inside = isOwn ? blocks(cell, across(column, wide)) : [],
        last = inside.at(-1)
      cells.push(
        element('w:tc', {}, [
          properties(column, wide, tall > 1 ? setting('w:vMerge', 'restart') : undefined, look),
          ...inside,
          ...(last?.name === 'w:p' ? [] : [element('w:p')]),
        ]),
      )
      column += wide
    }
    const own = scope.properties('table-row', source.attributes['table:style-name'], 'table-row'),
      exact = length(own['style:row-height']),
      high = exact ?? length(own['style:min-row-height'])
    const settings = [
      ...(own['fo:keep-together'] === 'always' ? [element('w:cantSplit')] : []),
      ...(high === undefined || high <= 0
        ? []
        : [element('w:trHeight', { 'w:val': twips(high), 'w:hRule': exact === undefined ? 'atLeast' : 'exact' })]),
      ...(heading ? [element('w:tblHeader')] : []),
    ]
    return element('w:tr', {}, [...(settings.length === 0 ? [] : [element('w:trPr', {}, settings)]), ...cells])
  }
  for (const { row, heading } of rowsIn(table)) {
    const count = repeats(row, 'table:number-rows-repeated', 200_000)
    copies(row, count - 1)
    for (let i = 0; i < count; i++) {
      spend()
      rows.push(rowOf(row, heading))
    }
  }
  if (rows.length === 0) badOdt('A table has no rows')
  const align = scope.properties('table', table.attributes['table:style-name'], 'table')['table:align']
  return element('w:tbl', {}, [
    element('w:tblPr', {}, [
      element('w:tblW', { 'w:w': twips(total), 'w:type': 'dxa' }),
      align === 'center' || align === 'right' ? setting('w:jc', align) : undefined,
      element('w:tblLayout', { 'w:type': 'fixed' }),
    ]),
    element(
      'w:tblGrid',
      {},
      sizes.map((w) => element('w:gridCol', { 'w:w': twips(w) })),
    ),
    ...rows,
  ])
}
export const covered = (table: Element): boolean =>
  [...rowsIn(table)].some(({ row }) =>
    childrenOf(row, 'table:covered-table-cell').some((cell) => elementsOf(cell).length > 0),
  )
