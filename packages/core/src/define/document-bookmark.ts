import { z } from 'zod'
const id = z.string().min(1)
const offset = z.int().nonnegative()
const links = z.array(z.strictObject({ block: id, from: offset, to: offset }))
export const documentBookmark = z.discriminatedUnion('missing', [
  z.strictObject({
    name: id,
    links,
    missing: z.literal(false),
    mark: id,
    first: id,
    last: id,
    from: offset,
    to: offset,
  }),
  z.strictObject({ name: id, links, missing: z.literal(true) }),
])
