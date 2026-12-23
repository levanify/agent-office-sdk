import { z } from 'zod'

export const localCell = z
  .string()
  .regex(/^(?:[A-Z]{1,2}|[A-W][A-Z]{2}|X[A-E][A-Z]|XF[A-D])[1-9]\d{0,6}$/)
  .refine((address) => Number(address.replace(/^[A-Z]+/, '')) <= 1_048_576)
