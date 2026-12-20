import { isblank } from '../formulas/information/isblank.ts'
import { iserr } from '../formulas/information/iserr.ts'
import { isna } from '../formulas/information/isna.ts'
import { istext } from '../formulas/information/istext.ts'
import { isnontext } from '../formulas/information/isnontext.ts'
import { islogical } from '../formulas/information/islogical.ts'
import { isref } from '../formulas/information/isref.ts'
import { iseven } from '../formulas/information/iseven.ts'
import { isodd } from '../formulas/information/isodd.ts'
import { isformula } from '../formulas/information/isformula.ts'
import { na } from '../formulas/information/na.ts'
import { n } from '../formulas/information/n.ts'
import { t } from '../formulas/information/t.ts'
import { type } from '../formulas/information/type.ts'
import { errorType } from '../formulas/information/error-type.ts'
import { sheet } from '../formulas/information/sheet.ts'
import { sheets } from '../formulas/information/sheets.ts'

export const informationFunctions = [
  isblank, iserr, isna, istext, isnontext, islogical, isref, iseven, isodd, isformula, na, n, t, type, errorType,
  sheet, sheets,
] as const
