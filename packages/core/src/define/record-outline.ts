import { z } from 'zod'
import { giving } from './action.ts'

export function rowOutline(id: z.ZodString) {
  return giving({
    parent: id.nullable(),
    depth: z.int().nonnegative(),
    position: z.int().nonnegative(),
    collapsed: z.boolean(),
    children: z.int().nonnegative(),
  })
}
