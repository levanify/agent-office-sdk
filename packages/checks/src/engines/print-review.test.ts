import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { pagesToPdf } from '@office/server'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { inOffice } from '../server/changed-in-office.ts'
import { pagesIn } from './read-pages.ts'

const now = '2026-12-22T08:00:00.000Z'
function host() {
  let id = 0
  return {
    context: () => ({
      now,
      author: 'owner',
      ids: { next: () => 'key' + ++id },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function value<T>(reply: T | Refusal): T {
  if (isRefusal(reply)) throw Error(reply.message)
  return reply
}
const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
type Book = ReturnType<typeof workbooks.create>
function setup() {
  const source = workbooks.create('Print', host())
  try {
    value(
      source.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Qty', 'Value', 'Outside'],
            [10, '=A2*2', 'Private'],
            [20, 40],
            [30, 60],
          ],
        },
        {
          edit: 'setPageSetup',
          sheet: 'Sheet1',
          repeatRows: 'Sheet1!1:1',
          printArea: 'Sheet1!A1:B4',
          breaksBeforeRows: ['Sheet1!3:3'],
          scale: 80,
          header: 'Page {page} of {pages}',
          footer: 'Internal',
        },
      ]),
    )
    const data = inOffice(value(source.exportOffice()).bytes, (xml) =>
      xml.replace('<f>A2*2</f>', '<f>FDS("price",A2)</f>'),
    )
    const session = value(workbooks.importOffice(data, 'Values.xlsx', host()))
    value(value(session.range('Sheet1!A2')).set([[11]]))
    return session
  } finally {
    source.dispose()
  }
}
const pages = (book: Book, range = 'Sheet1') => value(value(book.range(range)).pages(fonts))
async function print(book: Book, range?: string) {
  const planned = pages(book, range)
  const output = await pagesToPdf(planned, fonts, { title: 'Printed', made: new Date(now) })
  const result = pagesIn(output.bytes)
  return {
    words: result.map((p) =>
      p.words
        .toSorted((a, b) => (a.y === b.y ? a.x - b.x : a.y - b.y))
        .map((w) => w.text)
        .join(' '),
    ),
    positions: result.map((p) => p.words),
    notes: output.notExact,
  }
}
it('S16 F11 warns on the stale PDF page while retaining its break, footer and repeated row [cap:SH-80]', async () => {
  const book = setup()
  try {
    const revision = book.revision
    expect(value(value(book.range('Sheet1!B2')).read()).cells[0]?.[0]?.state).toBe('out_of_date')
    const printed = await print(book)
    expect(printed.words).toHaveLength(2)
    expect(printed.words[0]).toContain('11 20')
    expect(printed.words[0]).toContain('Check results in B2')
    expect(printed.words[0]).toContain('missing or out of date')
    expect(printed.words[0]).toContain('Page 1 of 2')
    expect(printed.words[1]).toContain('Page 2 of 2')
    expect(printed.words[1]).toContain('Qty Value 20 40 30 60')
    for (const page of printed.words) {
      expect(page).not.toMatch(/Private|Outside/)
      expect(page).toContain('Internal')
    }
    expect(printed.words[1]).not.toContain('Check results')
    expect(printed.notes.join(' ')).toContain('Sheet1')
    expect(printed.notes.join(' ')).toContain('B2')
    expect(await print(book)).toEqual(printed)
    expect((await print(book, 'Sheet1!A3:B4')).notes).toEqual([])
    expect(book.revision).toBe(revision)
    value(book.undo())
    expect(pages(book).page(0)?.notExact.join(' ')).not.toContain('Check results')
    value(book.redo())
    expect(pages(book).page(0)?.notExact.join(' ')).toContain('Check results')
  } finally {
    book.dispose()
  }
})
it('S16 F11 includes repeated stale titles but skips hidden columns and keeps a tight footer clear [cap:SH-80]', async () => {
  const book = setup()
  try {
    value(
      book.edit([
        { edit: 'setPageSetup', sheet: 'Sheet1', repeatRows: 'Sheet1!1:2', margins: { bottom: 0, footer: 0 } },
      ]),
    )
    const printed = await print(book)
    expect(printed.words).toHaveLength(2)
    for (const words of printed.positions) {
      const warning = words.find((w) => w.text === 'Check')
      expect(warning).toBeDefined()
      expect(words.find((w) => w.text === 'B2')).toBeDefined()
      expect(words.find((w) => w.text === 'Internal')?.bottom).toBeLessThan(warning?.y ?? 0)
    }
    value(book.edit([{ edit: 'setSize', columns: 'Sheet1!B:B', size: 0 }]))
    const hidden = await print(book)
    expect(hidden.words.join(' ')).not.toContain('Check results')
    expect(hidden.notes.join(' ')).not.toContain('B2')
  } finally {
    book.dispose()
  }
})
it('S16 prints a fitted landscape chart with both category labels and reports the missing face [cap:SH-80]', async () => {
  const book = workbooks.create('Chart', host())
  try {
    value(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Region', 'Sales'],
            ['East', 14],
            ['North', 22],
          ],
        },
        { edit: 'addChart', on: 'Sheet1!A5', kind: 'column', title: 'Regions', data: { range: 'Sheet1!A1:B3' } },
        { edit: 'setStyle', range: 'Sheet1!A1', font: { name: 'Unknown Fiscal Face' } },
        { edit: 'setPageSetup', sheet: 'Sheet1', direction: 'landscape', fitWide: 1, fitTall: 1 },
      ]),
    )
    const planned = pages(book)
    expect(planned.count).toBe(1)
    expect(planned.page(0)).toMatchObject({ width: 841.89, height: 595.28 })
    const result = await print(book)
    expect(result.positions[0]?.filter((w) => w.text === 'East')).toHaveLength(2)
    expect(result.positions[0]?.filter((w) => w.text === 'North')).toHaveLength(2)
    expect(result.words[0]).toContain('Regions')
    expect(result.notes.join(' ')).toMatch(/Unknown Fiscal Face is drawn with .+/)
    expect(result.words[0]).not.toContain('Check results')
  } finally {
    book.dispose()
  }
})

it('S16 detects a second-page column reversal even when the same quantities appear [cap:SH-80]', async () => {
  const book = setup()
  try {
    value(
      value(book.range('Sheet1!A3:B4')).set([
        [40, 20],
        [60, 30],
      ]),
    )
    const result = await print(book)
    expect(result.words[1]).toContain('Qty Value 40 20 60 30')
    expect(result.words[1]).not.toContain('Qty Value 20 40 30 60')
  } finally {
    book.dispose()
  }
})
