import { atOnce, neverOver, startedLater, type Steps } from '@office/core'
import type { Workbook } from '../model/open-workbook.ts'
import { Calculator, calculatorOf } from './calculate.ts'
import type { RustModule } from './rust-module.ts'
import { openedCalmly } from './usual-instead.ts'

export const startCalculating = (book: Workbook): Calculator => atOnce(startingToCalculate(book))
export function* startingToCalculate(book: Workbook, isOver = neverOver, engine?: RustModule): Steps<Calculator> {
  const here = calculatorOf(book)
  if (here !== undefined) return here
  const made = yield* openedCalmly(engine, (one) =>
    startedLater((start) => new Calculator(book, undefined, start, isOver, one)),
  )
  book.takeTouched()
  book.calculateWith(made)
  return made
}
