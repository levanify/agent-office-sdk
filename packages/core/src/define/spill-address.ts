import { z } from 'zod'

export const spillBlocker = z
  .string()
  .regex(/^(?:[A-Z]{1,2}|[A-W][A-Z]{2}|X[A-E][A-Z]|XF[A-D])[1-9]\d{0,6}$/)
  .refine((address) => Number(address.replace(/^[A-Z]+/, '')) <= 1_048_576)
  .optional()
  .describe('First cell in this sheet blocking the array, in A1 notation')
