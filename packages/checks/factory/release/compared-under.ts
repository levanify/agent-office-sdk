import { Schema } from 'effect'
import { taking } from '@office/core'

const words = Schema.Trim.check(Schema.isMinLength(1))
const pairs: ReadonlyMap<string, string> = new Map([
  ['SH-47-EXT', 'SH-47'],
  ['SH-60-EXT', 'SH-60'],
  ['DO-51-EXT', 'DO-51'],
])
const named = taking({ id: words, under: words, parts: Schema.Array(words).check(Schema.isMinLength(1)) })
export type Under = typeof named.Type
export const readUnder = (text: string): readonly Under[] =>
  Schema.decodeUnknownSync(Schema.Array(named))(JSON.parse(text))
export interface OfficeRows {
  readonly id: string
  readonly build: string
  readonly operations: readonly string[]
}
export interface Missing {
  readonly id: string
  readonly proof: 'works' | 'keeps data' | 'office' | 'speed'
  readonly why: string
}
interface Seen {
  readonly missing: readonly Missing[]
  readonly receipts: readonly OfficeRows[]
  readonly build: string | undefined
}
export function comparedUnder(list: readonly Under[], { missing, receipts, build }: Seen) {
  const compared: Under[] = [],
    errors: string[] = [],
    whyNot = new Map<string, string>()
  for (const one of list) {
    const { id, under, parts } = one
    if (pairs.get(id) !== under) {
      errors.push(`${id} may not be compared under ${under}`)
      continue
    }
    const operations = receipts
      .filter((receipt) => receipt.id === under && receipt.build === build)
      .flatMap((receipt) => receipt.operations)
    if (operations.length === 0) {
      errors.push(`${under} has no receipt of the frozen commit, so ${id} cannot be compared under it`)
      continue
    }
    const absent = parts.filter((part) => !operations.some((operation) => operation.includes(part)))
    if (absent.length === 0) compared.push(one)
    else whyNot.set(id, `The comparison of ${under} does not show: ${absent.join(', ')}`)
  }
  const isCompared = ({ id, proof }: Missing): boolean => proof === 'office' && compared.some((one) => one.id === id)
  return {
    compared,
    errors,
    missing: missing
      .filter((one) => !isCompared(one))
      .map((one) => (one.proof === 'office' ? { ...one, why: whyNot.get(one.id) ?? one.why } : one)),
  }
}
