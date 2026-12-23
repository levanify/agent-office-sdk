import { z } from 'zod'

const words = z.string().trim().min(1)
const named = z.strictObject({ id: words, under: words, parts: z.array(words).nonempty().readonly() })
export type Under = z.infer<typeof named>
export const readUnder = (text: string): readonly Under[] => z.array(named).parse(JSON.parse(text))
export interface OfficeRows {
  readonly id: string
  readonly build: string
  readonly operations: readonly string[]
}
interface Missing {
  readonly id: string
  readonly proof: 'works' | 'keeps data' | 'office' | 'speed'
  readonly why: string
}
interface Seen {
  readonly missing: readonly Missing[]
  readonly receipts: readonly OfficeRows[]
  readonly build: string | undefined
}
export function comparedUnder(_list: readonly Under[], { missing }: Seen) {
  const compared: Under[] = [],
    errors: string[] = []
  return { compared, errors, missing }
}
