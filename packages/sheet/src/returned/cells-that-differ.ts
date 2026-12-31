import { Result } from 'effect'
import { readAs } from '@office/core'
import { contentOf } from '../changing/recording.ts'
import { same } from '../changing/same.ts'
import type { CellWas, Content } from '../changing/step.ts'
import { isReadable } from '../calculator/formula-tree.ts'
import { blocksOf } from '../changing/splitting.ts'
import { storeFormula } from '../calculator/formula-text.ts'
import type { Box } from '../model/address.ts'
import { sameScalar } from '../file/cell-values.ts'
import { ErrorValue, type Cell, type RichText, type Scalar } from '../model/cell.ts'
import { index, type ColumnKey, type RowKey } from '../model/ids.ts'
import { placeOfCell } from '../model/place.ts'
import type { CellStyle } from '../model/style.ts'
import type { SheetReader } from '../model/workbook.ts'
import type { Crossing } from './crossing.ts'
import { styleAt, type Looks } from './looks-that-differ.ts'
import type { SheetPair } from './structure.ts'
import type { Taking } from './taking.ts'

export interface Compared {
  readonly fromGave: Crossing
  readonly fromCame: Crossing
  readonly looks: Looks
}
interface Spot {
  readonly row: number
  readonly column: number
  readonly was: Cell | undefined
  readonly now: Cell | undefined
}
const perEdit = 2_000
const isWithin = (boxes: readonly Box[], { row, column }: Pick<Spot, 'row' | 'column'>): boolean =>
  boxes.some((b) => row >= b.fromRow && row <= b.toRow && column >= b.fromColumn && column <= b.toColumn)
const evenText = (value: Scalar): Scalar => (typeof value === 'string' ? value.replaceAll('\r\n', '\n') : value)
const plainRich = (rich: RichText | undefined): unknown =>
  rich === undefined || rich.every((r) => r.font === undefined)
    ? undefined
    : rich.map(({ text, font }) => ({
        text,
        bold: font?.bold === true,
        italic: font?.italic === true,
        strike: font?.strike === true,
        underline: font?.underline ?? 'none',
        raised: font?.raised ?? 'none',
        colour: font?.colour,
      }))

export function* spotsIn(was: SheetReader, now: SheetReader): Generator<Spot> {
  const rows = new Set<number>()
  const inside = (sheet: SheetReader): void => {
    for (const key of sheet.filledRows.keys()) {
      const at = sheet.rows.positionOf(key)
      if (at !== undefined) rows.add(at)
    }
  }
  inside(was)
  inside(now)
  for (const row of [...rows].sort((a, b) => a - b)) {
    const before = filled(was, row),
      after = filled(now, row)
    for (const column of [...new Set([...before.keys(), ...after.keys()])].sort((a, b) => a - b))
      yield { row, column, was: before.get(column), now: after.get(column) }
  }
}
function filled(sheet: SheetReader, row: number): ReadonlyMap<number, Cell> {
  const key = sheet.rows.keyAt(row),
    cells = new Map<number, Cell>()
  for (const [column, cell] of key === undefined ? [] : (sheet.cellsIn(key) ?? [])) {
    const at = sheet.columns.positionOf(column)
    if (at !== undefined) cells.set(at, cell)
  }
  return cells
}
const saidAsFormula = (text: string): Scalar | undefined =>
  /^true\(\)$/i.test(text)
    ? true
    : /^false\(\)$/i.test(text)
      ? false
      : Result.getOrUndefined(readAs(ErrorValue, { error: text.toUpperCase() }))
const constantOf = ({ typed, formula }: Cell): Scalar | undefined => {
  const [only, ...more] = formula?.parts ?? []
  return formula === undefined
    ? evenText(typed)
    : more.length > 0 || typeof only !== 'string'
      ? undefined
      : saidAsFormula(only)
}
const shortened = (value: Scalar): Scalar => (typeof value === 'number' ? Number(value.toPrecision(15)) : value)
const isTableAsFormula = (tables: readonly Box[], spot: Spot): boolean => {
  const [first] = spot.now?.formula?.parts ?? []
  return (
    isWithin(tables, spot) &&
    spot.now?.formula?.kind === 'plain' &&
    typeof first === 'string' &&
    /^(?:TABLE|MULTIPLE\.OPERATIONS)\(/i.test(first)
  )
}
export const isBlank = (cell: Cell | undefined): boolean =>
  cell === undefined || cell.spilledFrom !== undefined || (cell.typed === null && cell.formula === undefined)
function saysTheSame({ was, now }: Spot, { gave, came }: SheetPair, { fromGave, fromCame }: Compared): boolean {
  if (isBlank(was) || isBlank(now)) return isBlank(was) === isBlank(now)
  if (was === undefined || now === undefined) return false
  if (was.formula !== undefined && now.formula !== undefined)
    return fromGave.said(gave, was.formula) === fromCame.said(came, now.formula)
  return (
    constantOf(was) !== undefined &&
    sameScalar(shortened(constantOf(was) ?? null), shortened(constantOf(now) ?? null)) &&
    same(plainRich(was.rich), plainRich(now.rich))
  )
}
function contentFrom(
  taking: Taking,
  cell: Cell | undefined,
  { came }: SheetPair,
  { fromCame }: Compared,
): Content | undefined {
  if (cell === undefined || isBlank(cell)) return undefined
  if (cell.formula === undefined) return contentOf({ ...cell, result: undefined })
  if (fromCame.isForeign(cell.formula)) {
    taking.note(
      'Some formulas read another workbook that this file did not read before. Their last numbers were taken over, without the formulas',
    )
    return contentOf({
      ...cell,
      typed: cell.result !== undefined && 'value' in cell.result ? cell.result.value : null,
      formula: undefined,
      result: undefined,
    })
  }
  const { kind, parts, area } = fromCame.formula(came, cell.formula)
  return {
    formula: storeFormula({ kind, parts, area: kind === 'dynamic' ? undefined : area }),
    result: { state: 'missing' },
  }
}
function staysHere(taking: Taking, spot: Spot, tables: readonly Box[]): boolean {
  if (isTableAsFormula(tables, spot)) {
    taking.note('A sensitivity table came back as ordinary formulas. The table stays as it was here')
    return true
  }
  if (spot.now?.formula === undefined || isReadable(spot.now.formula)) return false
  taking.note('Some formulas in the file are written in a way that we cannot read. Those cells stay as they were here')
  return true
}
interface Change {
  readonly was: CellWas
  readonly linked: boolean
}
export function takeCells(taking: Taking, pair: SheetPair, compared: Compared, pivots: readonly Box[]): void {
  const here = taking.mine.reader.sheet(pair.mine),
    before = taking.gave.reader.sheet(pair.gave),
    now = taking.came.sheet(pair.came)
  if (here === undefined || before === undefined || now === undefined) return
  const tables = blocksOf(before)
      .filter((b) => b.kind === 'data_table')
      .map((b) => b.box),
    links = new Map(taking.mine.reader.margin.links.map((l) => [l.at.toString(), l])),
    styles: CellStyle[] = [],
    numbers = new Map<string, number>(),
    changes: Change[] = []
  const styleNumber = (style: CellStyle): number => {
    const key = JSON.stringify(style),
      known = numbers.get(key)
    if (known !== undefined) return known
    styles.push(style)
    numbers.set(key, styles.length - 1)
    return styles.length - 1
  }
  for (const spot of spotsIn(before, now)) {
    const row = here.rows.keyAt(spot.row),
      column = here.columns.keyAt(spot.column)
    if (row === undefined || column === undefined || isWithin(pivots, spot)) continue
    const was = styleAt(before, spot.row, spot.column),
      next = styleAt(now, spot.row, spot.column),
      mine = styleAt(here, spot.row, spot.column),
      looks = compared.looks.areSame(was, next)
        ? undefined
        : compared.looks.changed(taking.mine.reader.style(mine), was, next),
      changed = !saysTheSame(spot, pair, compared) && !staysHere(taking, spot, tables)
    const style =
        looks === undefined || same(looks, taking.mine.reader.style(mine)) ? {} : { style: index(styleNumber(looks)) },
      content = changed ? contentFrom(taking, spot.now, pair, compared) : undefined
    if (!changed && style.style === undefined) continue
    const place = placeOfCell(pair.mine, row, column),
      linked = changed && links.has(place)
    if (changed)
      askAbout(taking, {
        place,
        linked,
        hidFormula:
          spot.was?.formula === undefined &&
          here.cell(row, column)?.formula !== undefined &&
          spot.now?.formula === undefined,
      })
    changes.push({
      linked,
      was: { row, column, ...style, ...(!changed ? {} : content === undefined ? { absent: 'content' } : { content }) },
    })
  }
  const list = changes.flatMap(({ was }) =>
      was.absent === 'content' && was.style !== undefined
        ? [
            { row: was.row, column: was.column, absent: was.absent },
            { row: was.row, column: was.column, style: was.style },
          ]
        : [was],
    ),
    linked = new Set(changes.flatMap((c) => (c.linked ? [keyOf(c.was)] : []))),
    quiet = list.filter((c) => !linked.has(keyOf(c)))
  for (let at = 0; at < quiet.length; at += perEdit)
    taking.steps(
      [{ do: 'cells', sheet: pair.mine, ...using(styles, quiet.slice(at, at + perEdit)) }],
      `A change of cells on "${here.name}"`,
    )
  for (const { was, linked: isLinked } of changes) {
    const link = isLinked ? links.get(placeOfCell(pair.mine, was.row, was.column)) : undefined
    if (link !== undefined)
      taking.steps(
        [
          {
            do: 'cells',
            sheet: pair.mine,
            ...using(
              styles,
              list.filter((c) => keyOf(c) === keyOf(was)),
            ),
          },
          { do: 'citedLinks', items: [{ from: link }] },
        ],
        `A change of a linked number on "${here.name}"`,
      )
  }
}
const keyOf = ({ row, column }: { readonly row: RowKey; readonly column: ColumnKey }): string => `${row}/${column}`
function askAbout(
  taking: Taking,
  {
    place,
    linked,
    hidFormula,
  }: { readonly place: ReturnType<typeof placeOfCell>; readonly linked: boolean; readonly hidFormula: boolean },
): void {
  if (linked)
    taking.ask(
      place,
      'This number is linked to another file, and somebody typed over it in the Office file. If this goes in, the link goes',
    )
  else if (hidFormula)
    taking.ask(
      place,
      'This is a formula here. The file that was given out held only its number, and somebody typed another one over it. If this goes in, the formula goes',
    )
}
function using(
  all: readonly CellStyle[],
  cells: readonly CellWas[],
): { readonly styles: readonly CellStyle[]; readonly cells: readonly CellWas[] } {
  const used = [...new Set(cells.flatMap((c) => (c.style === undefined ? [] : [c.style])))],
    at = new Map(used.map((n, i) => [n, index(i)]))
  return {
    styles: used.flatMap((n) => all[n] ?? []),
    cells: cells.map((c) => {
      const style = c.style === undefined ? undefined : at.get(c.style)
      return style === undefined ? c : { ...c, style }
    }),
  }
}
