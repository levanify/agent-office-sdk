import { z } from 'zod'
export const feature = z.strictObject({
  id: z.string(),
  name: z.string(),
  product: z.string(),
  family: z.string(),
  scope: z.string(),
  status: z.string(),
  tested: z.string(),
  evidence: z.array(z.string()).readonly(),
  gaps: z.array(z.string()).readonly(),
  related: z.array(z.string()).readonly(),
  criterion: z.string(),
  owner: z.string(),
  gate: z.string(),
  published: z.string(),
})
export type Feature = z.infer<typeof feature>
