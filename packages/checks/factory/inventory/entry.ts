export const basics = ['works', 'saved', 'undone', 'refused'] as const
export type Basic = (typeof basics)[number]
export type WhyWithout = 'open' | 'changes nothing' | 'makes a copy'
export interface Entry {
  readonly id: string
  readonly name: string
  readonly edits: readonly string[]
  readonly without?: Readonly<Partial<Record<Basic, WhyWithout>>>
  readonly isTimed?: true
}
export interface Product {
  readonly name: string
  readonly entries: readonly Entry[]
  readonly edits: readonly string[]
  readonly functions: readonly string[]
}
export interface Proof {
  readonly basic: Basic | 'timed'
  readonly file: string
}
export interface Facts {
  readonly names: ReadonlyMap<string, string>
  readonly tests: ReadonlyMap<string, readonly string[]>
  readonly proofs: ReadonlyMap<string, readonly Proof[]>
  readonly marked: ReadonlyMap<string, readonly string[]>
}
export const editsOfEveryFile: ReadonlySet<string> = new Set(['rename', 'citeSource', 'removeSource'])
