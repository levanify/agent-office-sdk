import { z } from 'zod'
import { taking } from './action.ts'
import { id, version } from './fields.ts'
import { move } from './record-kanban.ts'

export const boardAt = taking({ id, frame: id, revision: version })
export type BoardAt = Readonly<z.infer<typeof boardAt>>
export const boardMove = taking({ ...boardAt.shape, move })
export type BoardMove = Readonly<z.infer<typeof boardMove>>
