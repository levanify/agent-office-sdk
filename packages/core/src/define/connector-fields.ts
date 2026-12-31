import * as Schema from 'effect/Schema'
import { giving } from './action.ts'

const point = { x: Schema.Finite, y: Schema.Finite }
const index = Schema.Natural
const endpoint = Schema.Union([
  giving({ ...point, target: Schema.String.check(Schema.isMinLength(1)), site: index }),
  giving(point).check(
    Schema.makeFilter((end) => end['target'] === undefined && end['site'] === undefined, {
      message: 'An attached end names its shape and site',
    }),
  ),
])
export const connectorFields = {
  connectionSites: Schema.optional(Schema.Array(giving({ ...point, index }))),
  connector: Schema.optional(giving({ start: endpoint, end: endpoint })),
}
