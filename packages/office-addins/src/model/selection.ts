import type { Field } from './fields.ts'
import type { ShownCell } from '@office/draw'
import type { ValueAt } from '@office/sheet'

type SourceIdentity = { readonly table: { readonly id: string; readonly name: string }; readonly definedName?: never }
  | { readonly definedName?: string; readonly table?: never }
export type Selection = SourceIdentity & Rectangle
export interface Rectangle {
  readonly fields: readonly Field[]
  readonly sheetId: string
  readonly sheetName: string
  readonly address: string
  readonly row: number
  readonly column: number
  readonly dateSystem: 'unknown'
  readonly rows: readonly (readonly Cell[])[]
  readonly shown: ValueAt['shown']
  readonly hiddenRows: readonly boolean[]
  readonly hiddenColumns: readonly boolean[]
}
export type Value = { readonly kind: 'number'; readonly value: number } | { readonly kind: 'boolean'; readonly value: boolean }
  | { readonly kind: 'empty'; readonly value: null } | { readonly kind: 'text' | 'error'; readonly value: string }
export type Cell = Value & Pick<ShownCell, 'formula' | 'format'> & { readonly text: string }
