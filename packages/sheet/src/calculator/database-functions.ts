import { daverage } from '../formulas/database/daverage.ts'
import { dcount } from '../formulas/database/dcount.ts'
import { dcounta } from '../formulas/database/dcounta.ts'
import { dget } from '../formulas/database/dget.ts'
import { dmax } from '../formulas/database/dmax.ts'
import { dmin } from '../formulas/database/dmin.ts'
import { dproduct } from '../formulas/database/dproduct.ts'
import { dstdev } from '../formulas/database/dstdev.ts'
import { dstdevp } from '../formulas/database/dstdevp.ts'
import { dsum } from '../formulas/database/dsum.ts'
import { dvar } from '../formulas/database/dvar.ts'
import { dvarp } from '../formulas/database/dvarp.ts'

export const databaseFunctions = [daverage, dcount, dcounta, dget, dmax, dmin, dproduct, dstdev, dstdevp, dsum, dvar, dvarp] as const
