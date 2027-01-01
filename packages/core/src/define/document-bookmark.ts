import * as Schema from 'effect/Schema'
import { oneBy } from './one-by.ts'
import { giving } from './action.ts'
const id = Schema.String.check(Schema.isMinLength(1))
const offset = Schema.Natural
const links = Schema.Array(giving({ block: id, from: offset, to: offset }))
export const documentBookmark = oneBy('missing', [
  giving({
    name: id,
    links,
    missing: Schema.Literal(false),
    mark: id,
    first: id,
    last: id,
    from: offset,
    to: offset,
  }),
  giving({ name: id, links, missing: Schema.Literal(true) }),
])
