import { z } from 'zod'
import { giving } from './action.ts'

const point = { x: z.number(), y: z.number() }
const index = z.number().int().nonnegative()
const endpoint = z.union([
  giving({ ...point, target: z.string().min(1), site: index }),
  giving(point).refine(
    (end) => end['target'] === undefined && end['site'] === undefined,
    'An attached end names its shape and site',
  ),
])
export const connectorFields = {
  connectionSites: z.array(giving({ ...point, index })).optional(),
  connector: giving({ start: endpoint, end: endpoint }).optional(),
}
