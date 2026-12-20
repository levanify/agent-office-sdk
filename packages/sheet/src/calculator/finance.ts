import { oddfprice } from '../formulas/finance/oddfprice.ts'
import { oddfyield } from '../formulas/finance/oddfyield.ts'
import { oddlprice } from '../formulas/finance/oddlprice.ts'
import { oddlyield } from '../formulas/finance/oddlyield.ts'
import { amorlinc } from '../formulas/finance/amorlinc.ts'
import { amordegrc } from '../formulas/finance/amordegrc.ts'
import { rate } from '../formulas/finance/rate.ts'
import { accrint } from '../formulas/finance/accrint.ts'
import { coupdaybs } from '../formulas/finance/coupdaybs.ts'
import { coupdays } from '../formulas/finance/coupdays.ts'
import { coupncd } from '../formulas/finance/coupncd.ts'
import { coupnum } from '../formulas/finance/coupnum.ts'
import { couppcd } from '../formulas/finance/couppcd.ts'
import { cumipmt } from '../formulas/finance/cumipmt.ts'
import { cumprinc } from '../formulas/finance/cumprinc.ts'
import { db } from '../formulas/finance/db.ts'
import { ddb } from '../formulas/finance/ddb.ts'
import { disc } from '../formulas/finance/disc.ts'
import { duration } from '../formulas/finance/duration.ts'
import { effect } from '../formulas/finance/effect.ts'
import { fv } from '../formulas/finance/fv.ts'
import { ipmt } from '../formulas/finance/ipmt.ts'
import { irr } from '../formulas/finance/irr.ts'
import { mduration } from '../formulas/finance/mduration.ts'
import { mirr } from '../formulas/finance/mirr.ts'
import { nominal } from '../formulas/finance/nominal.ts'
import { nper } from '../formulas/finance/nper.ts'
import { npv } from '../formulas/finance/npv.ts'
import { pmt } from '../formulas/finance/pmt.ts'
import { ppmt } from '../formulas/finance/ppmt.ts'
import { price } from '../formulas/finance/price.ts'
import { pv } from '../formulas/finance/pv.ts'
import { rri } from '../formulas/finance/rri.ts'
import { sln } from '../formulas/finance/sln.ts'
import { syd } from '../formulas/finance/syd.ts'
import { tbillprice } from '../formulas/finance/tbillprice.ts'
import { tbillyield } from '../formulas/finance/tbillyield.ts'
import { vdb } from '../formulas/finance/vdb.ts'
import { xirr } from '../formulas/finance/xirr.ts'
import { xnpv } from '../formulas/finance/xnpv.ts'
import { yield_ } from '../formulas/finance/yield.ts'
import { dollarde } from '../formulas/finance/dollarde.ts'
import { dollarfr } from '../formulas/finance/dollarfr.ts'
import { ispmt } from '../formulas/finance/ispmt.ts'
import { pduration } from '../formulas/finance/pduration.ts'
import { fvschedule } from '../formulas/finance/fvschedule.ts'
import { coupdaysnc } from '../formulas/finance/coupdaysnc.ts'
import { tbilleq } from '../formulas/finance/tbilleq.ts'
import { accrintm } from '../formulas/finance/accrintm.ts'
import { intrate } from '../formulas/finance/intrate.ts'
import { pricedisc } from '../formulas/finance/pricedisc.ts'
import { received } from '../formulas/finance/received.ts'
import { yielddisc } from '../formulas/finance/yielddisc.ts'
import { pricemat } from '../formulas/finance/pricemat.ts'
import { yieldmat } from '../formulas/finance/yieldmat.ts'

export const finance = [
  rate,
  accrint,
  coupdaybs,
  coupdays,
  coupncd,
  coupnum,
  couppcd,
  cumipmt,
  cumprinc,
  db,
  ddb,
  disc,
  duration,
  effect,
  fv,
  ipmt,
  irr,
  mduration,
  mirr,
  nominal,
  nper,
  npv,
  pmt,
  ppmt,
  price,
  pv,
  rri,
  sln,
  syd,
  tbillprice,
  tbillyield,
  vdb,
  xirr,
  xnpv,
  yield_,
  dollarde,
  dollarfr,
  ispmt,
  pduration,
  fvschedule,
  coupdaysnc,
  tbilleq,
  accrintm,
  intrate,
  pricedisc,
  received,
  yielddisc,
  pricemat,
  yieldmat,
  oddfprice,
  oddfyield,
  oddlprice,
  oddlyield,
  amorlinc,
  amordegrc,
] as const
