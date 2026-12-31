import { Schema } from 'effect'
import { Change, LocalCopy, OpenArtifact } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { atNine, contextOf, done } from '../changing/on-the-rich-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import type { Box } from '../model/address.ts'
import { sheet as kind } from '../public.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { oldNumbersIn, saidToHold } from './old-numbers.ts'

const everywhere: Box = { fromRow: 1, toRow: 9, fromColumn: 1, toColumn: 9 },
  b1 = { row: 1, column: 2 } as const
const old = (book: WorkbookReader, box = everywhere): readonly string[] =>
  book.sheets.flatMap((on) => oldNumbersIn(book, on, [box]).map(({ row, column }) => `${row}:${column}`))
const words = (book: WorkbookReader): readonly string[] => book.sheets.flatMap((on) => saidToHold(book, on, b1))
const start = (): Uint8Array =>
  saveSnapshot(
    writtenWorkbook({
      sheets: {
        One: {
          A1: 1,
          B1: { formula: '=_xll.PRICE(A1)', saved: 5 },
          C1: { formula: '=B1*2', saved: 11 },
          D1: { formula: '=_xll.PRICE(A1)' },
        },
      },
    }),
  )

it('F11 a page that only follows the server finds the old number that a person may let stand, and shows who said so while it stands', () => {
  const bytes = start(),
    server = new OpenArtifact(kind, bytes),
    copy = new LocalCopy(kind, bytes, 0)
  expect(old(copy.reader)).toEqual(['1:2'])
  expect(old(copy.reader, { ...everywhere, fromColumn: 3 })).toEqual([])
  const edit = { edit: 'confirmResults', range: 'One!B1', oldIsFine: true } as const,
    waiting = copy.edit([edit], contextOf(), 'c_1', 'Still holds')
  if ('refusal' in waiting) throw new Error(waiting.refusal.message)
  const taken = (revision: number, changeId: string, recorded: Change['recorded']): void => {
    copy.take(
      Schema.decodeUnknownSync(Change)({
        id: `h_${revision}`,
        revision,
        changeId,
        by: 'u_1',
        byName: 'Ann',
        via: 'web',
        session: 's_1',
        at: '2026-12-19T09:00:00Z',
        requestId: 'q_1',
        undoes: [],
        says: 'Edit',
        recorded,
      }),
    )
  }
  taken(1, 'c_1', done(server.accept(waiting.recorded.edits, atNine)))
  expect([old(copy.reader), words(copy.reader)]).toEqual([[], [expect.stringMatching(/Ann.*2026-12-19.*still holds/)]])
  taken(
    2,
    'c_2',
    done(server.request([{ edit: 'setCells', at: 'One!A1', values: [[9]] }], contextOf('u_2', 'm'), atNine)),
  )
  expect([old(copy.reader), words(copy.reader)]).toEqual([['1:2'], []])
})
