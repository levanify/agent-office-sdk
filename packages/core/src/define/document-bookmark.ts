import { z } from 'zod'
import { giving } from './action.ts'
const id = z.string().min(1)
const offset = z.int().nonnegative()
const links = z.array(giving({ block: id, from: offset, to: offset }))
export const documentBookmark = z.discriminatedUnion('missing', [
  giving({
    name: id,
    links,
    missing: z.literal(false),
    mark: id,
    first: id,
    last: id,
    from: offset,
    to: offset,
  }),
  giving({ name: id, links, missing: z.literal(true) }),
])
