import type { SettleContext } from '@office/core'
import type { Touched } from '../model/workbook.ts'

export interface Request extends Omit<SettleContext, 'atMost'> {
  readonly atMost?: number | undefined
  readonly touched: Touched
}
