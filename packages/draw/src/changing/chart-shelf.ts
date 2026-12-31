import { Schema } from 'effect'
import { Amount, UserText, refuse, type Context, type Refusal } from '@office/core'
import { letters } from '../charts/table-layout.ts'
import { cellsIn } from '../charts/table-place.ts'
import { plainTheme, type ChartTheme } from '../charts/theme-colours.ts'
import type { ChartFiles } from '../charts/chart-files.ts'
import type { Value } from '../charts/chart-spec.ts'
import type { CellBlock, ChartSeat, ChartWriter, WantedSeat, WritesCharts } from '../charts/has-charts.ts'
import { Margin } from '../model/margin.ts'

export const seededNumbers = (seed: number): (() => number) => {
  let a = seed
  return () => {
    a = (a * 1_664_525 + 1_013_904_223) % 4_294_967_296
    return a / 4_294_967_296
  }
}
export class ChartShelf implements WritesCharts<string> {
  readonly kind: 'deck' | 'sheet'
  readonly margin = new Margin()
  readonly cells = new Map<string, Value>()
  readonly old = new Set<string>()
  readonly #charts = new Map<string, { readonly seat: ChartSeat; readonly files: ChartFiles }>()
  readonly #theme: ChartTheme
  constructor(kind: 'deck' | 'sheet' = 'deck', theme: ChartTheme = plainTheme()) {
    this.kind = kind
    this.#theme = theme
  }
  readonly anchorFor = (address: string): UserText | undefined =>
    this.#charts.has(address) ? Schema.decodeUnknownSync(UserText)(address) : undefined
  readonly addressOf = (anchor: UserText): string => anchor
  get names(): readonly string[] {
    return [...this.#charts.keys()]
  }
  fill(sheet: string, rows: readonly (readonly Value[])[]): void {
    rows.forEach((row, r) => {
      row.forEach((v, c) => {
        this.cells.set(`${sheet}!${letters(c + 1)}${r + 1}`, v)
      })
    })
  }
  readonly charts: ChartWriter<string> = {
    find: (address) => {
      const name = this.#charts.has(address) ? address : this.names.find((n) => n.startsWith('s_'))
      return name === undefined ? refuse('invalid', 'There is no such chart') : Schema.decodeUnknownSync(UserText)(name)
    },
    files: (at) => this.#charts.get(at)?.files,
    held: (at) => this.#charts.get(at)?.files,
    house: () => ({ size: 12, background: this.kind === 'sheet', theme: () => this.#theme }),
    fresh: (files) => files,
    cells: (address) => this.#block(address),
    seat: (wanted: WantedSeat<string>, context: Context) => ({
      at: Schema.decodeUnknownSync(UserText)(`s_${context.ids.next()}`),
      within: Schema.decodeUnknownSync(UserText)('page'),
      name: Schema.decodeUnknownSync(UserText)(wanted.name ?? 'Chart'),
      x: size(wanted.x ?? 40),
      y: size(wanted.y ?? 60),
      width: size(wanted.width ?? 480),
      height: size(wanted.height ?? 270),
    }),
    seatOf: (at) => this.#charts.get(at)?.seat,
    put: (at, files) => {
      const chart = this.#charts.get(at)
      if (chart !== undefined) this.#charts.set(at, { seat: chart.seat, files })
      return undefined
    },
    isRoom: () => true,
    add: (seat, files) => {
      this.#charts.set(seat.at, { seat, files })
      return undefined
    },
    take: (at) => {
      this.#charts.delete(at)
    },
  }
  #block(address: string): CellBlock | Refusal<'invalid'> | undefined {
    const at = this.kind === 'deck' ? undefined : cellsIn(address)
    if (at === undefined) return this.kind === 'deck' ? undefined : refuse('invalid', `"${address}" is not a range`)
    const rows = Array.from({ length: at.lastRow - at.row + 1 }, (_, r) =>
        Array.from(
          { length: at.lastColumn - at.column + 1 },
          (__, c) => `${at.sheet}!${letters(at.column + c)}${at.row + r}`,
        ),
      ),
      name = (r: number, c: number): string => `$${letters(at.column + c)}$${at.row + r}`
    return {
      values: rows.map((r) => r.map((cell) => this.cells.get(cell) ?? null)),
      formats: rows.map((r) => r.map(() => undefined)),
      rowKeys: rows.map((_, i) => at.row + i),
      columnKeys: rows[0]?.map((_, i) => at.column + i),
      old: rows.flat().filter((cell) => this.old.has(cell)).length,
      missing: 0,
      from: (top, left, bottom, right) =>
        `${at.sheet}!${name(top, left)}${top === bottom && left === right ? '' : `:${name(bottom, right)}`}`,
    }
  }
}
const size = (n: number): ChartSeat['x'] => Schema.decodeUnknownSync(Amount)(n)
export function shelfContext(linked: Context['linked'] = () => undefined): Context {
  let count = 0
  return {
    ids: {
      next: () => {
        count++
        return String(count).padStart(8, '0')
      },
    },
    author: 'u_1',
    now: '2026-12-18T00:00:00.000Z',
    linked,
    upload: () => undefined,
  }
}
