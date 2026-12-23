import type { RawEdit } from '@office/core'
import { quotedSheet, writeBox } from '../model/address.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { readingAt } from './cell-words.ts'
import { choiceOfKeys } from './choice-keys.ts'
import { formatOfFormula } from './dated-formulas.ts'
import { closedBrackets } from './formula-words.ts'
import { judgeTyped, type Offered } from '../calculator/input-rules.ts'
import { copyCells, setCells, setStyle } from './raw-edits.ts'
import { boxOfPick, isOneCell } from './states/choosing.ts'
import type { Sent } from './states/questions.ts'
import { readKeyed, type Typed } from '../changing/typed-text.ts'

export type TypedEdits =
  | { readonly edits: readonly RawEdit[]; readonly says: string; readonly notice?: string }
  | { readonly message: string }
  | { readonly says: string; readonly confirm: string }
const offeredBy = (value: Typed['value']): Offered =>
  typeof value === 'string' && value.startsWith('=')
    ? { formula: value }
    : { value: typeof value === 'object' && value !== null ? value.text : value }
export const writesMore = (sheet: SheetReader, { everywhere }: Sent): boolean =>
  everywhere !== undefined && !isOneCell(choiceOfKeys(sheet, everywhere))
export function typedEdits(book: WorkbookReader, sheet: SheetReader, { at, text, everywhere, sure }: Sent): TypedEdits {
  const reading = readingAt(book, sheet, at),
    typed = readKeyed(text.startsWith('=') ? closedBrackets(text) : text, reading),
    { value } = typed,
    name = `${quotedSheet(sheet.name)}!`,
    here = writeBox({ fromRow: at.row, toRow: at.row, fromColumn: at.column, toColumn: at.column })
  const format =
    typed.format ??
    (reading.format === 'General' && typeof value === 'string' ? formatOfFormula(value, reading) : undefined)
  const judged = judgeTyped(book, sheet, at, offeredBy(value)),
    says = `Type in ${here}`
  if (judged?.kind === 'stop') return { message: judged.message }
  const areas =
      everywhere === undefined
        ? [here]
        : choiceOfKeys(sheet, everywhere).picks.map((pick) =>
            writeBox(boxOfPick(pick), pick.whole === 'sheet' ? 'rows' : pick.whole),
          ),
    [first = here] = areas
  const alone = areas.length === 1 && first === here,
    edits = [
      setCells(name + here, [[value]]),
      ...(alone ? [] : areas.map((area) => copyCells(name + here, name + area, { what: 'formulas' }))),
      ...(format === undefined ? [] : areas.map((area) => setStyle(name + area, { numberFormat: format }))),
    ]
  if (judged?.kind === 'warning') return sure === true ? { edits, says } : { says, confirm: judged.message }
  return { edits, says, ...(judged === undefined ? {} : { notice: judged.message }) }
}
