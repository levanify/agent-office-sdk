import { refuse } from '@office/core'
import { linkedTable, type TableSource } from '@office/draw'
import type { Texts } from './table-edit.ts'
export { TableSource, sourceDimensions, sourceCheck } from '@office/draw'

type Source = typeof TableSource.Type
interface Input {
  readonly source?: Source | undefined
  readonly content?: typeof Texts.Type | undefined
}
export function tableContent({ source, content }: Input, rows?: number, columns?: number) {
  if (source === undefined) return content
  if (content !== undefined) return refuse('invalid', 'Choose either linked spreadsheet cells or content')
  return linkedTable(source, rows, columns)
}
