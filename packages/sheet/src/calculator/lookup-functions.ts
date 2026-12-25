import { getpivotdata } from '../formulas/lookup/getpivotdata.ts'
import { query } from '../formulas/lookup/query.ts'
import { column } from '../formulas/lookup/column.ts'
import { index } from '../formulas/lookup/index.ts'
import { match } from '../formulas/lookup/match.ts'
import { offset } from '../formulas/lookup/offset.ts'
import { row } from '../formulas/lookup/row.ts'
import { transpose } from '../formulas/lookup/transpose.ts'
import { vlookup } from '../formulas/lookup/vlookup.ts'
import { choose } from '../formulas/lookup/choose.ts'
import { hlookup } from '../formulas/lookup/hlookup.ts'
import { lookup } from '../formulas/lookup/lookup.ts'
import { xlookup } from '../formulas/lookup/xlookup.ts'
import { xmatch } from '../formulas/lookup/xmatch.ts'
import { indirect } from '../formulas/lookup/indirect.ts'
import { address } from '../formulas/lookup/address.ts'
import { rows } from '../formulas/lookup/rows.ts'
import { columns } from '../formulas/lookup/columns.ts'
import { hyperlink } from '../formulas/lookup/hyperlink.ts'
import { filter } from '../formulas/lookup/filter.ts'
import { sort } from '../formulas/lookup/sort.ts'
import { sortby } from '../formulas/lookup/sortby.ts'
import { unique } from '../formulas/lookup/unique.ts'
import { sequence } from '../formulas/lookup/sequence.ts'
import { vstack } from '../formulas/lookup/vstack.ts'
import { hstack } from '../formulas/lookup/hstack.ts'
import { choosecols } from '../formulas/lookup/choosecols.ts'
import { chooserows } from '../formulas/lookup/chooserows.ts'
import { wrapcols } from '../formulas/lookup/wrapcols.ts'
import { wraprows } from '../formulas/lookup/wraprows.ts'
import { expand } from '../formulas/lookup/expand.ts'
import { areas } from '../formulas/lookup/areas.ts'
import { formulatext } from '../formulas/lookup/formulatext.ts'
import { take } from '../formulas/lookup/take.ts'
import { drop } from '../formulas/lookup/drop.ts'
import { tocol } from '../formulas/lookup/tocol.ts'
import { torow } from '../formulas/lookup/torow.ts'
import { mdeterm } from '../formulas/lookup/mdeterm.ts'
import { munit } from '../formulas/lookup/munit.ts'
import { mmult } from '../formulas/lookup/mmult.ts'
import { minverse } from '../formulas/lookup/minverse.ts'
import { subtotal } from '../formulas/lookup/subtotal.ts'
import { aggregate } from '../formulas/lookup/aggregate.ts'

export const lookupFunctions = [
  getpivotdata,
  query,
  column,
  index,
  match,
  offset,
  row,
  transpose,
  vlookup,
  choose,
  hlookup,
  lookup,
  xlookup,
  xmatch,
  indirect,
  address,
  rows,
  columns,
  hyperlink,
  filter,
  sort,
  sortby,
  unique,
  sequence,
  vstack,
  hstack,
  choosecols,
  chooserows,
  wrapcols,
  wraprows,
  expand,
  areas,
  formulatext,
  take,
  drop,
  tocol,
  torow,
  mdeterm,
  munit,
  mmult,
  minverse,
  subtotal,
  aggregate,
] as const
