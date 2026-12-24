import { isRefusal, refuse, type Refusal } from '@office/core'
import type { IndexedPdfReader } from '@office/pdf'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'

export function readLetters(reader: IndexedPdfReader, ask: ReadAsk, place: string): ReadPart | Refusal {
  const page = Number(place.slice('pdf.letters '.length))
  if (ask.what !== 'object' || !/^pdf\.letters [1-9][0-9]*$/.test(place) || page > reader.count)
    return refuse('invalid', 'Use object with pdf.letters and a page number')
  const rows = reader.letters(page)
  if (isRefusal(rows)) return rows
  const view = reader.navigate({ page, zoom: 1 })
  if (isRefusal(view)) return view
  const start = Number(ask.after ?? 0)
  if (!Number.isSafeInteger(start) || start < 0 || (start > 0 && start >= rows.length))
    return refuse('invalid', 'Use the next PDF letters cursor')
  const end = Math.min(start + ask.limit, rows.length)
  const sheet = { page, width: view.frame.width, height: view.frame.height, matrix: view.matrix, warnings: [] }
  return {
    objects: rows.slice(start, end).map((letters, i) => ({
      id: `w_${start + i}`,
      kind: 'letters',
      place,
      pdf: { ...sheet, letters: { ...letters, countsSpaces: reader.countsSpaces === true } },
    })),
    marks: new Map(),
    ...(end < rows.length ? { next: String(end) } : {}),
  }
}
