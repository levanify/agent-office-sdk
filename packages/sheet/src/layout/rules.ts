import { ConditionalStyles, type Asker, type RuleLook as Result } from '../calculator/conditional-styles.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { CellLooks } from './cell-looks.ts'
import { barOf, type Bar } from './data-bars.ts'
import { iconOf, type Icon } from './icons.ts'

export type { Asker }
export type RuleLook = Result<Bar, Icon>
export function displayRules(book: WorkbookReader, sheet: SheetReader, looks: Pick<CellLooks, 'colour'>, ask: Asker) {
  return new ConditionalStyles<Bar, Icon>(
    book,
    sheet,
    { colour: looks.colour, bar: (value, limits, rule) => barOf(value, limits, rule, looks), icon: iconOf },
    ask,
  )
}
