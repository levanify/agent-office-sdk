import { z } from 'zod'
import { giving, taking } from './action.ts'
import { id, version } from './fields.ts'

const action = z.literal('deck.coedit')
const place = z.string().min(1).max(500).describe('A slide, a shape or a table cell on it, such as Slide 2/Title 1')
const sequence = z.int().positive()
export const coeditCommand = z.discriminatedUnion('step', [
  taking({ action, step: z.literal('join'), revision: version, selection: place }),
  taking({ action, step: z.literal('observe'), session: id }),
  taking({ action, step: z.literal('select'), session: id, sequence, revision: version, selection: place }),
  taking({ action, step: z.literal('leave'), session: id, sequence }),
])
export const coeditScreen = giving({
  revision: version,
  selection: z.string().optional(),
  collaborators: z.array(giving({ name: z.string(), selection: z.string().optional() })),
})
