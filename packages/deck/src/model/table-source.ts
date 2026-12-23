import type { z } from 'zod'
import { refuse } from '@office/core'
import { linkedTable, type TableSource } from '@office/draw'
import type { Texts } from './table-edit.ts'
export { TableSource, sourceDimensions, sourceCheck } from '@office/draw'

type Source = z.infer<typeof TableSource>
interface Input {
  readonly source?: Source | undefined
  readonly content?: z.infer<typeof Texts> | undefined
}
export function tableContent({ source, content }: Input, rows?: number, columns?: number) {
  if (source === undefined) return content
  if (content !== undefined) return refuse('invalid', 'Choose either linked spreadsheet cells or content')
  return linkedTable(source, rows, columns)
}
