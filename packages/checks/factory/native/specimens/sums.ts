import type { WorkbookEdit } from '@office/sheet'
import type { Scalar } from '../parts.ts'
import { type Specimen, workbook } from '../specimen.ts'

type Entry = string | number | boolean | null | { readonly kind: 'text'; readonly text: string }
interface Sums {
  readonly line: string
  readonly name: string
  readonly did: string
  readonly given?: Readonly<Record<string, readonly (readonly Entry[])[]>>
  readonly before?: readonly WorkbookEdit[]
  readonly answers: readonly (readonly [formula: string, answer: Scalar, ...caps: readonly string[]])[]
}
const typed = (rows: readonly (readonly Entry[])[]): Entry[][] => rows.map((row) => [...row])
export function sums({ line, name, did, given = {}, before = [], answers }: Sums): Specimen {
  return {
    name,
    program: 'Excel',
    make: () =>
      workbook([
        ...before,
        ...Object.entries(given).map(([at, rows]) => ({
          edit: 'setCells' as const,
          at: at.includes('!') ? at : 'Sheet1!' + at,
          values: typed(rows),
        })),
        ...answers.map(([formula], n) => ({
          edit: 'setCells' as const,
          at: 'Sheet1!A' + (n * 2 + 1),
          values: [['=' + formula]],
        })),
      ]),
    claims: answers.map(([formula, expected, ...caps], n) => ({
      line,
      caps,
      did: did + ': ' + formula,
      file: { ['Sheet1!A' + (n * 2 + 1) + ' value']: expected },
    })),
  }
}
export const text = (words: string): Entry => ({ kind: 'text', text: words })
