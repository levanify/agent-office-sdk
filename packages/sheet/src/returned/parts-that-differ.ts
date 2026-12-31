import { readAs, Amount } from '@office/core'
import { Result, Schema } from 'effect'
import { same } from '../changing/same.ts'
import { Step, type SizeWas, type Swap } from '../changing/step.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import { Page, type FormatRule, type LineSize } from '../model/sheet-parts.ts'
import type { SheetReader } from '../model/workbook.ts'
import type { Compared } from './cells-that-differ.ts'
import {
  formatRules,
  inputRules,
  links,
  merges,
  notes,
  sparklines,
  swapsFor,
  tables,
  type Listed,
} from './part-kinds.ts'
import type { SheetPair } from './structure.ts'
import type { Taking } from './taking.ts'

const zero: Amount = Schema.decodeUnknownSync(Amount)(0)
interface Trio {
  readonly mine: SheetReader
  readonly gave: SheetReader
  readonly came: SheetReader
}
export function trioOf(taking: Taking, pair: SheetPair): Trio | undefined {
  const mine = taking.mine.reader.sheet(pair.mine),
    gave = taking.gave.reader.sheet(pair.gave),
    came = taking.came.sheet(pair.came)
  return mine === undefined || gave === undefined || came === undefined ? undefined : { mine, gave, came }
}
const hundredth = (n: number): number => Math.round(n * 100) / 100
function shortPage(part: object | null): object | null {
  const page = part === null || !('margins' in part) ? undefined : Result.getOrUndefined(readAs(Page, part))
  if (page === undefined) return part
  const {
    margins: { left, right, top, bottom, header: above, footer: under },
    scale,
    header = '',
    footer = '',
    ...rest
  } = page
  return {
    ...rest,
    scale: scale ?? 100,
    header,
    footer,
    margins: [left, right, top, bottom, header === '' ? 0 : above, footer === '' ? 0 : under].map(hundredth),
  }
}
const inOrder = (sheet: SheetReader): readonly FormatRule[] =>
  sheet.parts.formatRules.toSorted((a, b) => a.priority - b.priority)
export type Automatic = (sheet: SheetReader) => ReadonlySet<number>
export function takeParts(taking: Taking, pair: SheetPair, compared: Compared, automatic: Automatic): void {
  const all = trioOf(taking, pair)
  if (all === undefined) return
  const { mine, gave, came } = all,
    { fromGave, fromCame } = compared,
    on = `On "${mine.name}", a change of`
  const swap = <T extends object>(
    listed: Listed<T>,
    pick: (sheet: SheetReader) => readonly T[],
    step: (items: readonly Swap<T>[]) => typeof Step.Encoded,
  ): readonly T[] => {
    const { swaps: items, now } = swapsFor(
      {
        mine: pick(mine),
        gave: { sheet: gave.id, list: pick(gave), crossing: fromGave },
        came: { sheet: came.id, list: pick(came), crossing: fromCame },
      },
      listed,
      taking.ids.next,
    )
    if (items.length > 0) taking.steps([Schema.decodeUnknownSync(Step)(step(items))], `${on} ${listed.called}`)
    return now
  }
  const sheet = mine.id
  swap(
    merges,
    (s) => s.parts.merges,
    (items) => ({ do: 'merges', sheet, items: [...items] }),
  )
  swap(
    tables,
    (s) => s.parts.tables,
    (items) => ({ do: 'tables', sheet, items: [...items] }),
  )
  swap(
    links,
    (s) => s.parts.links,
    (items) => ({ do: 'links', sheet, items: [...items] }),
  )
  swap(
    inputRules,
    (s) => s.parts.inputRules,
    (items) => ({ do: 'inputRules', sheet, items: [...items] }),
  )
  const rules = swap(formatRules, inOrder, (items) => ({ do: 'formatRules', sheet, items: [...items] }))
  if (
    rules.length === came.parts.formatRules.length &&
    rules.some((rule, i) => i > 0 && rule.priority < (rules[i - 1]?.priority ?? 0))
  )
    taking.steps(
      [
        Schema.decodeUnknownSync(Step)({
          do: 'formatRules',
          sheet,
          items: rules.map((from, i) => ({ from, to: { ...from, priority: i + 1 } })),
        }),
      ],
      `${on} the order of the rules for colours`,
    )
  swap(
    notes,
    (s) => s.parts.notes,
    (items) => ({ do: 'notes', sheet, items: [...items] }),
  )
  swap(
    sparklines,
    (s) => s.parts.sparklines,
    (items) => ({ do: 'sparklines', sheet, items: [...items] }),
  )
  const whole = (step: 'filter' | 'view' | 'page' | 'protection', called: string): void => {
    const from = gave.parts[step],
      to = came.parts[step]
    if (!same(fromGave.canonical(gave.id, shortPage(from)), fromCame.canonical(came.id, shortPage(to))))
      taking.steps(
        [
          Schema.decodeUnknownSync(Step)({
            do: step,
            sheet,
            from: fromGave.value(gave.id, from),
            to: fromCame.value(came.id, to),
          }),
        ],
        `${on} ${called}`,
      )
  }
  whole('filter', 'the filter')
  whole('view', 'the view')
  whole('page', 'the page setup')
  whole('protection', 'the protection')
  const standard = ({
    parts: { standardWidth, standardHeight },
  }: SheetReader): { readonly standardWidth: number; readonly standardHeight: number } => ({
    standardWidth,
    standardHeight,
  })
  if (
    Math.abs(gave.parts.standardWidth - came.parts.standardWidth) > 0.5 ||
    Math.abs(gave.parts.standardHeight - came.parts.standardHeight) > 0.5
  )
    taking.steps(
      [Schema.decodeUnknownSync(Step)({ do: 'standard', sheet, from: standard(gave), to: standard(came) })],
      `${on} the standard sizes`,
    )
  if (gave.visibility !== came.visibility)
    taking.steps(
      [
        Schema.decodeUnknownSync(Step)({
          do: 'self',
          sheet,
          from: { name: mine.name, visibility: gave.visibility },
          to: { name: mine.name, visibility: came.visibility },
        }),
      ],
      `${on} whether it shows`,
    )
  takeSizes(taking, all, compared, automatic)
}
interface Sizes<Key> {
  readonly sizes: ReadonlyMap<Key, LineSize>
  readonly positionOf: (key: Key) => number | undefined
}
function byPosition<Key>({ sizes, positionOf }: Sizes<Key>): ReadonlyMap<number, LineSize> {
  return new Map(
    [...sizes].flatMap(([key, size]) => {
      const at = positionOf(key)
      return at === undefined ? [] : [[at, size] as const]
    }),
  )
}
function takeSizes(taking: Taking, { mine, gave, came }: Trio, { looks }: Compared, automatic: Automatic): void {
  const said = (size: LineSize | undefined, isAutomatic: boolean): SizeWas => ({
    hidden: size?.hidden ?? false,
    level: size?.level ?? zero,
    folded: size?.folded ?? false,
    ...(size?.filtered === true ? { filtered: true } : {}),
    ...(size?.size === undefined || isAutomatic ? {} : { size: size.size }),
  })
  const differ = <Key extends RowKey | ColumnKey>(
    was: ReadonlyMap<number, LineSize>,
    now: ReadonlyMap<number, LineSize>,
    keyAt: (at: number) => Key | undefined,
    here: ReadonlyMap<Key, LineSize>,
    auto: readonly [ReadonlySet<number>, ReadonlySet<number>],
  ): readonly { readonly key: Key; readonly from: SizeWas; readonly to: SizeWas }[] =>
    [...new Set([...was.keys(), ...now.keys()])]
      .sort((a, b) => a - b)
      .flatMap((at) => {
        const old = was.get(at),
          next = now.get(at),
          key = keyAt(at),
          from = said(old, auto[0].has(at)),
          read = said(next, auto[1].has(at)),
          to =
            from.size !== undefined && read.size !== undefined && Math.abs(from.size - read.size) < 0.1
              ? { ...read, size: from.size }
              : read,
          number = [old?.style ?? 0, next?.style ?? 0] as const,
          mineStyle = key === undefined ? undefined : here.get(key)?.style
        if (key === undefined) return []
        const look = looks.areSame(...number)
          ? undefined
          : looks.changed(taking.mine.reader.style(mineStyle ?? 0), ...number)
        return look === undefined && same(from, to)
          ? []
          : [{ key, from, to: look === undefined ? to : { ...to, look } }]
      })
  const none: ReadonlySet<number> = new Set(),
    rows = differ(
      byPosition({ sizes: gave.rowSizes, positionOf: gave.rows.positionOf }),
      byPosition({ sizes: came.rowSizes, positionOf: came.rows.positionOf }),
      mine.rows.keyAt,
      mine.rowSizes,
      [automatic(gave), automatic(came)],
    )
  const columns = differ(
      byPosition({ sizes: gave.columnSizes, positionOf: gave.columns.positionOf }),
      byPosition({ sizes: came.columnSizes, positionOf: came.columns.positionOf }),
      mine.columns.keyAt,
      mine.columnSizes,
      [none, none],
    ),
    on = `On "${mine.name}", a change of the`
  if (rows.length > 0)
    taking.steps(
      [
        Schema.decodeUnknownSync(Step)({
          do: 'rowSizes',
          sheet: mine.id,
          items: rows.map(({ key, from, to }) => ({ row: key, from, to })),
        }),
      ],
      `${on} row heights`,
    )
  if (columns.length > 0)
    taking.steps(
      [
        Schema.decodeUnknownSync(Step)({
          do: 'columnSizes',
          sheet: mine.id,
          items: columns.map(({ key, from, to }) => ({ column: key, from, to })),
        }),
      ],
      `${on} column widths`,
    )
}
