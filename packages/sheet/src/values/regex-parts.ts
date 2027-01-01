import { Result, Schema } from 'effect'

export class BadPattern extends Schema.TaggedError<BadPattern, { readonly brand: unique symbol }>()('BadPattern', {
  message: Schema.String,
}) {}
export function badPattern(message: string): never {
  return Result.getOrThrow(Result.fail(new BadPattern({ message })))
}
export type CharacterTest = (code: number) => boolean
export type Assertion = 'line start' | 'line end' | 'text start' | 'text end' | 'last line end' | 'edge' | 'no edge'
export type Pattern =
  | { readonly kind: 'one'; readonly test: CharacterTest }
  | { readonly kind: 'all'; readonly of: readonly Pattern[] }
  | { readonly kind: 'either'; readonly of: readonly Pattern[] }
  | { readonly kind: 'group'; readonly at: number; readonly of: Pattern }
  | {
      readonly kind: 'again'
      readonly of: Pattern
      readonly least: number
      readonly most: number
      readonly mode: 'greedy' | 'lazy' | 'possessive'
    }
  | { readonly kind: 'place'; readonly at: Assertion }
  | { readonly kind: 'look'; readonly ahead: boolean; readonly wanted: boolean; readonly of: Pattern }
  | { readonly kind: 'whole'; readonly of: Pattern }
  | { readonly kind: 'same'; readonly at: number | string; readonly anyCase: boolean }
export interface ReadPattern {
  readonly of: Pattern
  readonly groups: number
  readonly names: ReadonlyMap<string, number>
}
