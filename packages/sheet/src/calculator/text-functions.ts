import { arraytotext } from '../formulas/text/arraytotext.ts'
import { valuetotext } from '../formulas/text/valuetotext.ts'
import { concatenate } from '../formulas/text/concatenate.ts'
import { exact } from '../formulas/text/exact.ts'
import { left } from '../formulas/text/left.ts'
import { right } from '../formulas/text/right.ts'
import { text } from '../formulas/text/text.ts'
import { value } from '../formulas/text/value.ts'
import { concat } from '../formulas/text/concat.ts'
import { textjoin } from '../formulas/text/textjoin.ts'
import { len } from '../formulas/text/len.ts'
import { mid } from '../formulas/text/mid.ts'
import { find } from '../formulas/text/find.ts'
import { search } from '../formulas/text/search.ts'
import { substitute } from '../formulas/text/substitute.ts'
import { replace } from '../formulas/text/replace.ts'
import { trim } from '../formulas/text/trim.ts'
import { clean } from '../formulas/text/clean.ts'
import { upper } from '../formulas/text/upper.ts'
import { lower } from '../formulas/text/lower.ts'
import { proper } from '../formulas/text/proper.ts'
import { rept } from '../formulas/text/rept.ts'
import { unichar } from '../formulas/text/unichar.ts'
import { unicode } from '../formulas/text/unicode.ts'
import { char } from '../formulas/text/char.ts'
import { code } from '../formulas/text/code.ts'
import { fixed } from '../formulas/text/fixed.ts'
import { dollar } from '../formulas/text/dollar.ts'
import { numbervalue } from '../formulas/text/numbervalue.ts'
import { textbefore } from '../formulas/text/textbefore.ts'
import { textafter } from '../formulas/text/textafter.ts'
import { textsplit } from '../formulas/text/textsplit.ts'

export const textFunctions = [
  arraytotext,
  valuetotext,
  concatenate,
  exact,
  left,
  right,
  text,
  value,
  concat,
  textjoin,
  len,
  mid,
  find,
  search,
  substitute,
  replace,
  trim,
  clean,
  upper,
  lower,
  proper,
  rept,
  unichar,
  unicode,
  char,
  code,
  fixed,
  dollar,
  numbervalue,
  textbefore,
  textafter,
  textsplit,
] as const
