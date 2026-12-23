import { listOf, PersonId, record } from '@office/core'
import { Area } from './cell.ts'
import { SheetId } from './ids.ts'
import type { z } from 'zod'

export const RangePolicy = record({ area: Area, grants: listOf(PersonId) })
export type RangePolicy = z.infer<typeof RangePolicy>
export const RangeChange = record({ sheet: SheetId, area: Area, grants: listOf(PersonId).nullable() })
