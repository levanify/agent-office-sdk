import { listOf, PersonId, record } from '@office/core'
import { Area } from './cell.ts'
import { SheetId } from './ids.ts'
import { Schema } from 'effect'

export const RangePolicy = record({ area: Area, grants: listOf(PersonId) })
export type RangePolicy = typeof RangePolicy.Type
export const RangeChange = record({ sheet: SheetId, area: Area, grants: Schema.NullOr(listOf(PersonId)) })
