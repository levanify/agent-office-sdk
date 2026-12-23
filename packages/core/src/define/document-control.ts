import { z } from 'zod'
import { giving, word } from './action.ts'
const option = giving({
  value: z.string().regex(/^[A-Za-z0-9][A-Za-z0-9_.-]{0,39}$/),
  label: z.string().min(1).max(80),
})
export const documentControl = giving({
  options: z.array(option).min(2).max(32),
  selected: option.shape.value,
  status: z.boolean(),
  binding: z.string().optional(),
  access: word(['fixed', 'fill']).optional(),
})
