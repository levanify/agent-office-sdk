import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'

export function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

export function noteHost() {
  const context = { ...shelfContext(), authorName: 'Analyst' }
  return { context: () => context }
}

export function movedNotes() {
  const book = workbooks.create('Returns', noteHost())
  try {
    accepted(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!C7', values: [[42, 8, 5]] },
        { edit: 'setNote', cell: 'Sheet1!B7', text: 'Awaiting filing' },
        { edit: 'setNote', cell: 'Sheet1!C7', text: 'Tax included' },
        { edit: 'addComment', at: 'Sheet1!D7', text: 'Please confirm' },
        { edit: 'setNote', cell: 'Sheet1!E7', text: 'Replaced by value' },
      ]),
    )
    const original = accepted(book.objects('Sheet1!B7')).objects[0]?.id
    accepted(
      book.editAt(1, [
        { edit: 'insertRows', before: 'Sheet1!7', count: 1 },
        { edit: 'setNote', cell: 'Sheet1!E7', text: null },
      ]),
    )
    const moved = accepted(book.objects('Sheet1!B8')).objects[0]?.id
    return {
      original,
      moved,
      full: accepted(book.exportOffice('full')).bytes,
      clean: accepted(book.exportOffice('clean')).bytes,
    }
  } finally {
    book.dispose()
  }
}

export function reopenedNotes(bytes: Uint8Array) {
  const book = accepted(workbooks.importOffice(bytes, 'Returns.xlsx', noteHost()))
  try {
    const inspect = (place: string) => accepted(book.objects(place)).objects[0]?.cell
    const cells = ['B7', 'C7', 'B8', 'C8', 'D8', 'E8'].map((address) => {
      const cell = inspect('Sheet1!' + address)
      return [address, cell?.value ?? null, cell?.note ?? null]
    })
    const outcome = book.edit([{ edit: 'setNote', cell: 'Sheet1!D8', text: 'New note' }])
    return { cells, discussion: isRefusal(outcome) ? outcome.refused : 'available' }
  } finally {
    book.dispose()
  }
}

export function manyNotes() {
  const book = workbooks.create('Sites', noteHost())
  try {
    accepted(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[7]] },
        { edit: 'setNote', cell: 'Sheet1!A1', text: 'On site' },
        { edit: 'copyCells', from: 'Sheet1!A1', to: 'Sheet1!A2:A1481', what: 'everything' },
      ]),
    )
    const copy = accepted(workbooks.importOffice(accepted(book.exportOffice('full')).bytes, 'Sites.xlsx', noteHost()))
    try {
      const range = 'Sheet1!A1:A1481'
      const refused = copy.objects(range, { limit: 501 })
      const ids = new Set<string>()
      const pages: number[] = []
      let after: string | undefined
      do {
        const page = accepted(copy.objects(range, after === undefined ? { limit: 500 } : { limit: 500, after }))
        pages.push(page.objects.length)
        for (const { id, cell } of page.objects) {
          if (ids.has(id) || cell?.value !== 7 || cell.note !== 'On site')
            throw new Error('Repeated or lost note at ' + id)
          ids.add(id)
        }
        after = page.next
      } while (after !== undefined)
      return { count: ids.size, pages, over: isRefusal(refused) ? refused.refused : 'accepted' }
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
}
