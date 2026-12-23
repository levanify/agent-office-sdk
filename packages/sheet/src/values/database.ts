import type { ErrorValue, Scalar } from '../model/cell.ts'
import { sameWords } from './comparing.ts'
import { criterion, type Fits } from './criteria.ts'
import type { Desk } from './desk.ts'
import { toText } from './reading.ts'
import { type Block, failures, isFailure } from './value.ts'
import { hasWildcard } from './wildcards.ts'

type Condition = (row: number) => boolean

function fieldIndex(table: Block, field: Scalar) {
  if (isFailure(field)) return field
  if (typeof field === 'number' && Number.isInteger(field) && field >= 1 && field <= table.columns) return field - 1
  if (typeof field === 'string' && field !== '') {
    for (let column = 0; column < table.columns; column++) {
      const heading = table.at(0, column)
      if (!isFailure(heading) && sameWords(toText(heading), field)) return column
    }
  }
  return failures.value
}

function testFor(wanted: Scalar, date1904: boolean): Fits {
  if (wanted === '') return (value) => typeof value === 'string'
  if (
    typeof wanted === 'string' &&
    (/^=?(true|false)$/i.test(wanted) || (wanted.includes('~') && !/^[<>]|[*?]/.test(wanted)))
  ) {
    const exact = wanted.startsWith('='),
      text = exact ? wanted.slice(1) : wanted
    return (value) => typeof value === 'string' && sameWords(exact ? value : value.slice(0, text.length), text)
  }
  const judge = criterion(wanted, date1904)
  if (
    typeof wanted !== 'string' ||
    /^[=<>]/.test(wanted) ||
    hasWildcard(wanted) ||
    typeof judge.texts !== 'object' ||
    !('words' in judge.texts)
  )
    return judge.fits
  return (value) => typeof value === 'string' && sameWords(value.slice(0, wanted.length), wanted)
}

function conditions(desk: Desk, table: Block, criteria: Block) {
  desk.spend(criteria.columns * table.columns + criteria.rows * criteria.columns)
  const columns = Array.from({ length: criteria.columns }, (_, i) => {
    const heading = criteria.at(0, i)
    return isFailure(heading) ? failures.value : fieldIndex(table, toText(heading))
  })
  const alternatives: Condition[][] = []
  for (let row = 1; row < criteria.rows; row++) {
    const required: Condition[] = []
    for (const [i, column] of columns.entries()) {
      const wanted = criteria.at(row, i)
      if (wanted === null) continue
      if (typeof column === 'number') {
        const fits = testFor(wanted, desk.date1904)
        required.push((index) => fits(table.at(index, column)))
      } else {
        if (criteria.source === undefined || isFailure(criteria.at(0, i))) return column
        const test = desk.testRecords(criteria.source, row, i, table)
        if (test === undefined) return column
        required.push((index) => test(index - 1))
      }
    }
    alternatives.push(required)
  }
  return alternatives
}

export function matchingRecords(
  desk: Desk,
  table: Block,
  field: Scalar | undefined,
  criteria: Block,
): readonly Scalar[] | ErrorValue {
  if (table.rows < 2 || criteria.rows < 2) return failures.value
  const column = field === undefined ? undefined : fieldIndex(table, field)
  if (column !== undefined && typeof column !== 'number') return column
  const alternatives = conditions(desk, table, criteria)
  if ('error' in alternatives) return alternatives
  const matches: Scalar[] = []
  for (let row = 1; row < table.rows; row++) {
    const matched = alternatives.some((required) => {
      desk.spend(1 + required.length)
      return required.every((fits) => fits(row))
    })
    if (matched) matches.push(column === undefined ? 1 : table.at(row, column))
  }
  return matches
}

export function databaseNumbers(desk: Desk, table: Block, field: Scalar, criteria: Block) {
  const records = matchingRecords(desk, table, field, criteria)
  if ('error' in records) return records
  return records.find(isFailure) ?? records.filter((value) => typeof value === 'number')
}
