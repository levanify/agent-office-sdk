import { dcount } from '../formulas/database/dcount.ts'
import { dcounta } from '../formulas/database/dcounta.ts'
import { dget } from '../formulas/database/dget.ts'
import { dsum } from '../formulas/database/dsum.ts'

export const databaseFunctions = [dcount, dcounta, dget, dsum] as const
