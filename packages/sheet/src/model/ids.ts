import type { z } from 'zod'
import { lastingId, lastingNumber, trusted, type LastingIdSchema, type LastingNumberOf, type LastingNumberSchema } from '@office/core'

export const SheetId: LastingIdSchema<'SheetId', 'w_'> = lastingId('SheetId', 'w_')
export type SheetId = z.infer<typeof SheetId>
export const TableId: LastingIdSchema<'TableId', 'b_'> = lastingId('TableId', 'b_')
export type TableId = z.infer<typeof TableId>
export const RuleId: LastingIdSchema<'RuleId', 'e_'> = lastingId('RuleId', 'e_')
export type RuleId = z.infer<typeof RuleId>

export const RowKey: LastingNumberSchema<'RowKey'> = lastingNumber('RowKey')
export type RowKey = LastingNumberOf<'RowKey'>
export const ColumnKey: LastingNumberSchema<'ColumnKey'> = lastingNumber('ColumnKey')
export type ColumnKey = LastingNumberOf<'ColumnKey'>
export const Index: LastingNumberSchema<'Index'> = lastingNumber('Index')
export type Index = LastingNumberOf<'Index'>
export const rowKey = trusted(RowKey)
export const columnKey = trusted(ColumnKey)
export const index = trusted(Index)

export const rowName = (key: RowKey): string => `r_${key.toString(36)}`
export const columnName = (key: ColumnKey): string => `c_${key.toString(36)}`
const keyIn = (text: string): number | undefined => (/^[rc]_[0-9a-z]{1,10}$/.test(text) ? Number.parseInt(text.slice(2), 36) : undefined)
export const rowNamed = (text: string): RowKey | undefined => { const key = text.startsWith('r_') ? keyIn(text) : undefined; return key === undefined ? undefined : rowKey(key) }
export const columnNamed = (text: string): ColumnKey | undefined => { const key = text.startsWith('c_') ? keyIn(text) : undefined; return key === undefined ? undefined : columnKey(key) }

export const mostRows = 1_048_576
export const mostColumns = 16_384
