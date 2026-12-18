import { OpenArtifact, type Context, type RawEdit } from '@office/core'
import { sheet } from '@office/sheet'
import { describe, expect, it } from 'vitest'

type Value = string | number
const rows = 50_000, formulas = 500, accounts = 60, months = 24, changes = 21, block = 5_000, now = '2026-12-19T00:00:00Z'
const account = (n: number): string => `${n % 2 === 0 ? 'Account' : 'ACCOUNT'} ${n % accounts + 1}`, month = (n: number): number => 45_292 + 30 * (n % months)
const line = (row: number): readonly Value[] => [account(row * 7), month(row * 11), row * 37 % 9_973 / 100, row * 3]
const asked: { readonly [kind: string]: (n: number) => string } = {
  'add with two conditions': (n) => `=SUMIFS(Ledger!$C:$C,Ledger!$A:$A,"account ${n % accounts + 1}",Ledger!$B:$B,${month(n)})`,
  'count between two days': (n) => `=COUNTIFS(Ledger!$A:$A,"account ${n % accounts + 1}",Ledger!$B:$B,">=${month(n)}",Ledger!$B:$B,"<${month(n) + 30}")`,
  'look up a number': (n) => `=INDEX(Ledger!$C:$C,MATCH(${(n * 7_919 % rows + 1) * 3},Ledger!$D:$D,0))`,
}
class Ledger {
  #made = 0
  readonly #file = new OpenArtifact(sheet, sheet.empty('Ledger'))
  readonly #context: Context = { ids: { next: () => `k${(++this.#made).toString(36)}` }, author: 'u_me', now, linked: () => undefined, upload: () => undefined }
  change(...edits: readonly RawEdit[]): void {
    const done = this.#file.request(edits, this.#context, { now, fresh: 'no' })
    if ('refusal' in done) throw new Error(done.refusal.message)
  }
}
describe('how long one edit takes when many formulas read long columns', () => {
  for (const [kind, formula] of Object.entries(asked)) it(`N02 changes a row within 100 ms while ${formulas} formulas ${kind} over ${rows} rows`, () => {
    const book = new Ledger(), took: number[] = []
    book.change({ edit: 'renameSheet', sheet: 'Sheet1', name: 'Ledger' })
    book.change({ edit: 'addSheet', name: 'Summary' })
    for (let from = 0; from < rows; from += block) book.change({ edit: 'setCells', at: `Ledger!A${from + 1}`, values: Array.from({ length: block }, (_, i) => line(from + i + 1)) })
    book.change({ edit: 'setCells', at: 'Summary!A1', values: Array.from({ length: formulas }, (_, n) => [formula(n)]) })
    for (let n = 1; n <= changes; n++) {
      const from = performance.now()
      book.change({ edit: 'setCells', at: `Ledger!A${n * 7_907 % rows + 1}`, values: [[account(n), month(n), n / 8, n % 2 === 0 ? n : n * 3]] })
      took.push(performance.now() - from)
    }
    const sorted = [...took].sort((a, b) => a - b), half = sorted[changes >> 1] ?? Number.NaN
    process.stdout.write(`${formulas} formulas ${kind} over ${rows} rows: half under ${half.toFixed(1)} ms, all under ${(sorted.at(-1) ?? 0).toFixed(1)} ms\n`)
    expect(half).toBeLessThan(100)
  }, 60_000)
})
