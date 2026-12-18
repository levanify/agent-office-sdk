import { isRefusal } from '@office/core'
import { readFormula, writeFormula } from '../calculator/formula-text.ts'
import type { Cell, Formula } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { wordsIn } from './formula-words.ts'

interface HeldReference { readonly start: number; readonly end: number; readonly means: Formula; readonly written: string }
export interface HeldWords { readonly text: string; readonly references: readonly HeldReference[] }
export interface WordsNow { readonly text: string; readonly at: (position: number) => number }

export function holdWords(book: WorkbookReader, sheet: SheetReader, text: string): HeldWords {
  const references = wordsIn(text).flatMap((word): readonly HeldReference[] => {
    const means = word.kind === 'reference' ? readFormula(word.text, { book, sheet }) : undefined
    return means === undefined || isRefusal(means) || means.parts.length !== 1 || typeof means.parts[0] === 'string' ? [] : [{ start: word.start, end: word.end, means, written: writeFormula(means, { book, sheet }) }]
  })
  return { text, references }
}
export function wordsNow(book: WorkbookReader, sheet: SheetReader, { text, references }: HeldWords): WordsNow {
  const moved = references.flatMap(({ start, end, means, written }) => { const now = writeFormula(means, { book, sheet }); return now === written ? [] : [{ start, end, now }] })
  let next = '', from = 0
  for (const { start, end, now } of moved) { next += text.slice(from, start) + now; from = end }
  const at = (position: number): number => moved.reduce((sum, { start, end, now }) => (position >= end ? sum + now.length - (end - start) : position > start ? sum + Math.min(0, now.length - (position - start)) : sum), position)
  return { text: next + text.slice(from), at }
}
export const shapeOf = (book: WorkbookReader): string => JSON.stringify(book.sheets.map(({ id, name, rows, columns }) => [id, name, rows.runs, columns.runs]))
const work = (cell: Cell | undefined): string => JSON.stringify([cell?.typed ?? null, cell?.formula?.parts ?? null, cell?.style ?? 0])
export const sameWork = (a: Cell | undefined, b: Cell | undefined): boolean => a === b || work(a) === work(b)
