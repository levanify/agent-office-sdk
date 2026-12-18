import type { z } from 'zod'
import { lastingId, lastingText, type LastingIdSchema, type LastingTextSchema } from '@office/core'

export const SlideId: LastingIdSchema<'SlideId', 'p_'> = lastingId('SlideId', 'p_')
export type SlideId = z.infer<typeof SlideId>
export const ShapeId: LastingIdSchema<'ShapeId', 's_'> = lastingId('ShapeId', 's_')
export type ShapeId = z.infer<typeof ShapeId>
export const TableRowId: LastingIdSchema<'TableRowId', 'w_'> = lastingId('TableRowId', 'w_')
export type TableRowId = z.infer<typeof TableRowId>
export const TableColumnId: LastingIdSchema<'TableColumnId', 'g_'> = lastingId('TableColumnId', 'g_')
export type TableColumnId = z.infer<typeof TableColumnId>
export const KeptBytes: LastingTextSchema<'KeptBytes'> = lastingText('KeptBytes', 70_000_000)
export type KeptBytes = z.infer<typeof KeptBytes>

export const seedOf = (id: string): string => id.slice(2)
export const unitsPerPoint = 12_700
export const toUnits = (points: number): number => Math.round(points * unitsPerPoint)
export const toPoints = (units: number): number => units / unitsPerPoint
