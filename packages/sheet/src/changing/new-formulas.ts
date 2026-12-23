import { refuse, type RawEdit, type Refusal } from '@office/core'
import { calledIn, type NotKnown } from '../calculator/error-flow.ts'
import { whyExcelCannotLoad } from '../calculator/excel-loads.ts'
import type { Formula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'

export type RefusesFormula = (formula: Formula, home: SheetId) => Refusal<'invalid' | 'unsupported'> | undefined
function comingIn(later: readonly RawEdit[] | undefined): ReadonlySet<string> {
  return new Set(
    (later ?? []).flatMap((edit) =>
      (edit.edit === 'setName' || edit.edit === 'setTable') && typeof edit['name'] === 'string'
        ? [edit['name'].toLowerCase()]
        : [],
    ),
  )
}
function whyNot(book: WorkbookReader, { kind, name }: NotKnown): string {
  switch (kind) {
    case 'unknown function':
    case 'only Excel knows':
      return `We cannot calculate ${name} yet, so a formula with it is not written. Use other functions, or type the number`
    case 'circular name':
      return `The definition of ${name} has a circular reference. Change the named formula before using it`
    case 'unknown name':
      return `There is no name or table called ${name}, so a formula with it is not written. Put words in quotes, such as "${name}", or make the name first with setName`
    case 'other workbook':
      return `We do not calculate with ${book.outside.find((o) => `[${o.number}]` === name)?.name ?? 'another workbook'}, which is not here, so a formula with it is not written. Link to a file here with linkTo, or type the number`
  }
}
export function refusingFormulas(book: WorkbookReader, later?: readonly RawEdit[], defining?: string): RefusesFormula {
  const coming = comingIn(later)
  return (formula, home) => {
    const slip = whyExcelCannotLoad(formula)
    if (slip !== undefined) return refuse('invalid', slip)
    const no = calledIn(formula, book, home, defining).flatMap((called) =>
      called.kind === 'function' || (called.kind !== 'other workbook' && coming.has(called.name.toLowerCase()))
        ? []
        : [called],
    )[0]
    return no === undefined ? undefined : refuse('unsupported', whyNot(book, no))
  }
}
