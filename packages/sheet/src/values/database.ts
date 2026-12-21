import type { ErrorValue, Scalar } from '../model/cell.ts'
import { sameWords } from './comparing.ts'
import { criterion, type Fits } from './criteria.ts'
import type { Desk } from './desk.ts'
import { type Block, failures, isFailure } from './value.ts'
import { hasWildcard } from './wildcards.ts'

interface Condition { readonly column: number; readonly fits: Fits }

function fieldIndex(table: Block, field: Scalar) {
  if (isFailure(field)) return field
  if (typeof field === 'number' && Number.isInteger(field) && field >= 1 && field <= table.columns) return field - 1
  if (typeof field === 'string' && field !== '') {
    for (let column = 0; column < table.columns; column++) {
      const heading = table.at(0, column)
      if (typeof heading === 'string' && sameWords(heading, field)) return column
    }
  }
  return failures.value
}

function testFor(wanted: Scalar, date1904: boolean): Fits {
  const judge = criterion(wanted, date1904)
  if (typeof wanted !== 'string' || /^[=<>]/.test(wanted) || hasWildcard(wanted) || typeof judge.texts !== 'object' || !('words' in judge.texts)) return judge.fits
  return (value) => typeof value === 'string' && sameWords(value.slice(0, wanted.length), wanted)
}

function conditions(desk: Desk, table: Block, criteria: Block) {
  desk.spend(criteria.columns * table.columns + criteria.rows * criteria.columns)
  const columns: number[] = []
  for (let i = 0; i < criteria.columns; i++) {
    const column = fieldIndex(table, criteria.at(0, i))
    if (typeof column !== 'number') return column
    columns.push(column)
  }
  const alternatives: Condition[][] = []
  for (let row = 1; row < criteria.rows; row++) {
    const required: Condition[] = []
    for (const [i, column] of columns.entries()) {
      const wanted = criteria.at(row, i)
      if (isFailure(wanted)) return wanted
      if (wanted !== null && wanted !== '') required.push({ column, fits: testFor(wanted, desk.date1904) })
    }
    alternatives.push(required)
  }
  return alternatives
}

export function matchingRecords(desk: Desk, table: Block, field: Scalar | undefined, criteria: Block): readonly Scalar[] | ErrorValue {
  if (table.rows < 2 || criteria.rows < 2) return failures.value
  const column = field === undefined ? undefined : fieldIndex(table, field)
  if (column !== undefined && typeof column !== 'number') return column
  const alternatives = conditions(desk, table, criteria)
  if ('error' in alternatives) return alternatives
  const matches: Scalar[] = []
  for (let row = 1; row < table.rows; row++) {
    const matched = alternatives.some((required) => {
      desk.spend(1 + required.length)
      return required.every(({ column, fits }) => fits(table.at(row, column)))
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
