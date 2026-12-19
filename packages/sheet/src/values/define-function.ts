import type { BesideCells } from '../model/beside-cells.ts'
import type { Scalar } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import type { Block, Lambda, Range, Value } from './value.ts'

export interface Taken {
  readonly number: number
  readonly strict: number
  readonly text: string
  readonly truth: boolean
  readonly value: Scalar
  readonly values: Value
  readonly array: Block
  readonly arrays: Value
  readonly range: Range
  readonly lambda: Lambda
  readonly later: () => Value
}
export type Kind = keyof Taken
export type Take = Kind | `${Kind}?` | `${Kind}??` | `${Kind}*`
type Given<T> = T extends `${infer K extends Kind}??` ? Taken[K] | undefined : T extends `${infer K extends Kind}?` ? Taken[K] | undefined : T extends `${infer K extends Kind}*` ? readonly Taken[K][] : T extends Kind ? Taken[T] : never
type AllGiven<T extends readonly Take[]> = { readonly [I in keyof T]: Given<T[I]> }
type Group<T extends readonly Take[]> = readonly [] extends T ? readonly [] : readonly [readonly AllGiven<T>[]]

export interface FunctionDefinition<Takes extends readonly Take[], Again extends readonly Take[]> {
  readonly name: string
  readonly takes: Takes
  readonly again?: Again
  readonly least?: number
  readonly errors: 'passed' | 'swallowed'
  readonly gives?: 'one' | 'block' | 'range'
  readonly asks?: readonly BesideCells[]
  readonly looks?: 'elsewhere'
  readonly needsExcel?: (said: readonly (Scalar | undefined)[]) => boolean
  readonly calculate: (desk: Desk, ...inputs: [...AllGiven<Takes>, ...Group<Again>]) => Value
}
export interface SheetFunction {
  readonly name: string
  readonly takes: readonly Take[]
  readonly again: readonly Take[]
  readonly least: number
  readonly most: number
  readonly errors: 'passed' | 'swallowed'
  readonly gives: 'one' | 'block' | 'range'
  readonly asks: readonly BesideCells[]
  readonly looks: 'where its inputs say' | 'elsewhere'
  readonly needsExcel: (said: readonly (Scalar | undefined)[]) => boolean
  readonly calculate: (desk: Desk, inputs: readonly unknown[]) => Value
}
const mostInputs = 255

interface AnyDefinition extends Omit<FunctionDefinition<readonly Take[], readonly Take[]>, 'calculate'> { readonly calculate: (desk: Desk, ...inputs: readonly unknown[]) => Value }
export function defineFunction<const Takes extends readonly Take[], const Again extends readonly Take[] = readonly []>(d: FunctionDefinition<Takes, Again>): SheetFunction
export function defineFunction(d: AnyDefinition): SheetFunction {
  const again = d.again ?? [], open = d.takes.at(-1)?.endsWith('*') === true || again.length > 0
  return Object.freeze({
    name: d.name, takes: d.takes, again, least: d.least ?? d.takes.filter((t) => !/[?*]$/.test(t)).length + again.length, most: open ? mostInputs : d.takes.length,
    errors: d.errors, gives: d.gives ?? 'one', asks: d.asks ?? [], looks: d.looks ?? 'where its inputs say', needsExcel: d.needsExcel ?? ((): boolean => false),
    calculate: (desk: Desk, inputs: readonly unknown[]): Value => d.calculate(desk, ...inputs),
  })
}
