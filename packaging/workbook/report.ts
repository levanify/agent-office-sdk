import { isRefusal, type Refusal } from '@office/core'
import { pageAsSvg, type FontBook } from '@office/draw'
import { workbooks } from '@office/sheet'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

export function report(fonts: FontBook) {
  let id = 0
  const host = {
    context: () => ({
      ids: { next: () => 'sample' + ++id },
      now: '2026-12-19T00:00:00.000Z',
      author: 'demo',
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
  const original = workbooks.create('Quarter', host)
  value(
    original.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [[2, 3, '=A1*B1']] },
      { edit: 'setName', name: 'Units', means: 'Sheet1!A1' },
    ]),
  )
  const saved = value(original.save())
  original.dispose()
  const book = workbooks.open(saved, host)
  const units = value(book.range('Units')),
    total = value(book.range('Sheet1!C1'))
  const events: string[] = []
  const stop = book.onChange(({ kind, revision }) => events.push(kind + ' ' + revision))
  try {
    const before = value(units.read()).cells[0]?.[0]?.value
    value(units.set([[5]]))
    const after = value(total.read()).cells[0]?.[0]?.value
    const page = value(total.pages(fonts)).page(0)
    if (!page) throw new Error('Missing page')
    const svg = pageAsSvg(page, fonts, () => undefined)
    const office = value(book.exportOffice())
    const copy = value(workbooks.importOffice(office.bytes, 'Quarter.xlsx', host))
    const reopened = value(value(copy.range('Sheet1!C1')).read()).cells[0]?.[0]?.value
    copy.dispose()
    value(book.undo())
    const undone = value(total.read()).cells[0]?.[0]?.value
    return { before, after, reopened, undone, svg, events }
  } finally {
    stop()
    book.dispose()
  }
}
