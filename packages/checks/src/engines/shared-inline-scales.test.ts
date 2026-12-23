import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

function done<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}
function author() {
  let n = 0
  return {
    context: () => ({
      now: '2026-12-20T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'spark' + ++n },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
type Book = ReturnType<typeof workbooks.create>
const xml = (book: Book) => OfficePackage.open(done(book.exportOffice()).bytes).text('xl/worksheets/sheet1.xml') ?? ''
const groups = (book: Book) => xml(book).match(/<x14:sparklineGroup\b/g)?.length ?? 0
const reopened = (book: Book) => done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Trends.xlsx', author()))
const data = () => ({
  edit: 'setCells' as const,
  at: 'Sheet1!A1',
  values: [
    [-5, null, 15, 8],
    [5, 10, 4, 40],
    [4, 12, 6, 190],
  ],
})
const plotted = {
  edit: 'setSparkline',
  shared: true,
  target: 'Sheet1!E1:E2',
  source: 'Sheet1!A1:D2',
  axis: true,
  empty: 'gap',
} as const
const rebind = { ...plotted, target: 'Sheet1!E2', source: 'Sheet1!A3:D3' } as const

it('S28 keeps the unedited line on the same live scale through a source change, undo, redo and XLSX reopen [cap:SH-59] [cap:CMD-SPREADSHEET-SET-SPARKLINE]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  const first = (session: Book) => JSON.stringify(done(done(session.range('Sheet1!E1')).pages(fonts)).page(0))
  const book = workbooks.create('Trends', author())
  const look = { kind: 'line', colour: '#CC4477', markers: true } as const
  try {
    done(book.edit([data()]))
    done(book.edit([{ ...plotted, ...look }]))
    const original = first(book)
    expect(groups(book)).toBe(1)
    done(book.edit([{ ...rebind, ...look }]))
    expect(groups(book)).toBe(1)
    expect(xml(book)).toContain('Sheet1!A3:D3')
    const changed = first(book)
    expect(changed).not.toEqual(original)
    done(book.undo())
    expect(first(book)).toEqual(original)
    expect(xml(book)).toContain('Sheet1!A2:D2')
    done(book.redo())
    expect(first(book)).toEqual(changed)
    const copy = reopened(book)
    try {
      expect(first(copy)).toEqual(changed)
      expect(groups(copy)).toBe(1)
      done(copy.edit([{ edit: 'setCells', at: 'Sheet1!D3', values: [[320]] }]))
      expect(first(copy)).not.toEqual(changed)
      done(copy.edit([{ ...rebind, ...look, shared: false }]))
      const detached = first(copy)
      done(copy.edit([{ edit: 'setCells', at: 'Sheet1!D3', values: [[450]] }]))
      expect(first(copy)).toEqual(detached)
      expect(groups(copy)).toBe(2)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('S28 retains imported shared columns and win-loss bindings while separating incompatible styles [cap:SH-59]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  for (const kind of ['column', 'winLoss'] as const) {
    const original = workbooks.create('Trends', author())
    try {
      done(original.edit([data(), { ...plotted, kind }]))
      const book = reopened(original)
      try {
        const paint = () => JSON.stringify(done(done(book.range('Sheet1!E1')).pages(fonts)).page(0))
        const before = paint()
        done(book.edit([{ ...rebind, kind }]))
        expect(groups(book)).toBe(1)
        expect(xml(book)).toContain('Sheet1!A3:D3')
        expect(xml(book)).toContain('minAxisType="group"')
        if (kind === 'column') expect(paint()).not.toEqual(before)
        done(book.edit([{ ...rebind, kind, colour: '#CC4477' }]))
        expect(groups(book)).toBe(2)
        done(book.undo())
        expect(groups(book)).toBe(1)
        done(book.edit([{ edit: 'setSparkline', target: 'Sheet1!E2', source: null }]))
        expect(xml(book)).not.toContain('Sheet1!A3:D3')
        expect(xml(book)).toContain('Sheet1!A1:D1')
      } finally {
        book.dispose()
      }
    } finally {
      original.dispose()
    }
  }
})
