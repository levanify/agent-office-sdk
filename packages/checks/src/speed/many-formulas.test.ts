import { OpenArtifact, type Context, type RawEdit, type Recorded } from '@office/core'
import { sheet } from '@office/sheet'
import { describe, expect, it } from 'vitest'

const now = '2026-12-19T00:00:00Z', tries = 3, asked = { now, fresh: 'no' } as const
type Made = (n: number, rows: number) => readonly RawEdit[]
const typed = (at: string, value: unknown): RawEdit => ({ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] }), rowOf = (n: number, rows: number): number => 1 + n * 7 % rows, columnOf = (n: number, rows: number): string => ['G', 'H', 'I', 'J', 'K', 'L'][Math.floor(n / rows)] ?? 'M'
const line = (r: number): readonly (number | string)[] => [r, `=A${r}*2`, r === 1 ? '=B1' : `=C${r - 1}+B${r}`, `=SUM(A${Math.max(1, r - 10)}:A${r})`, `=IF(C${r}>50,D${r}/B${r},0)`]
const kinds: Readonly<Record<string, readonly [number, number, number, Made]>> = {
  '200 formulas of their own': [200, 4_000, 1_000, (n, rows) => [typed(`${columnOf(n, rows)}${rowOf(n, rows)}`, `=C${rowOf(n, rows)}*2`)]],
  '200 totals, each inside the last one': [200, 4_000, 1_500, (n) => [typed(`G${n + 1}`, `=SUM(A$1:A${n + 1})`)]],
  '5,000 formulas of their own': [5_000, 4_000, 5_000, (n, rows) => [typed(`${columnOf(n, rows)}${rowOf(n, rows)}`, `=C${rowOf(n, rows)}*2`)]],
  '50 rows put in, with a total in each': [50, 4_000, 4_000, (n, rows) => [{ edit: 'insertRows', before: `Sheet1!${rowOf(n, rows)}`, count: 1 }, typed(`G${rowOf(n, rows)}`, '=SUM(A1:B3)')]],
}
class LargeSheet {
  #made = 0
  readonly #file = new OpenArtifact(sheet, sheet.empty('Plan'))
  readonly #context: Context = { ids: { next: () => `k${(++this.#made).toString(36)}` }, author: 'u_me', now, linked: () => undefined, upload: () => undefined }
  constructor(rows: number) { this.#work([{ edit: 'setCells', at: 'Sheet1!A1', values: Array.from({ length: rows }, (_, i) => line(i + 1)) }]) }
  #work(edits: readonly RawEdit[]): Recorded {
    const done = this.#file.request(edits, this.#context, asked)
    if ('refusal' in done) throw new Error(done.refusal.message)
    return done
  }
  least(edits: readonly RawEdit[]): number {
    return Math.min(...Array.from({ length: tries }, () => {
      const from = process.threadCpuUsage(), done = this.#work(edits), { user, system } = process.threadCpuUsage(from)
      this.#file.takeBack(done)
      return (user + system) / 1_000
    }))
  }
}
describe('how long a request with many formulas takes on a large sheet', () => {
  it.each(Object.entries(kinds))('N02 takes %s', (kind, [count, rows, most, made]) => {
    const took = new LargeSheet(rows).least(Array.from({ length: count }, (_, n) => made(n, rows)).flat())
    process.stdout.write(`${kind}, ${rows * 4} formulas on the sheet: ${took.toFixed(0)} ms of work\n`)
    expect(took).toBeLessThan(most)
  }, 120_000)
  it('N02 takes a time that follows the size of the request, and not the request times the sheet', () => {
    const request = Array.from({ length: 400 }, (_, n) => typed(`G${n + 1}`, `=C${n + 1}*2`)), [small, large] = [1_000, 8_000].map((rows) => { const file = new LargeSheet(rows); return file.least(request) - file.least([typed('G1', '=C1*2')]) })
    if (small === undefined || large === undefined) throw new Error('Two sizes are measured')
    process.stdout.write(`400 formulas: ${small.toFixed(0)} ms of work on 4,000 formulas, ${large.toFixed(0)} ms on 32,000\n`)
    expect(large).toBeLessThan(4 * small + 100)
  }, 120_000)
})
