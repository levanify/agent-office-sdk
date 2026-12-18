import { escapeText } from '@office/ooxml'
import { shownValue, type Cell, type ErrorCode } from '../model/cell.ts'
import { writeEscaped } from './escaped-text.ts'
import type { SharedTexts } from './shared-texts.ts'

const errorsInFiles: ReadonlySet<ErrorCode> = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA'])
export const longestText = 32_767
export interface WrittenValue { readonly type: string | undefined; readonly value: string | undefined }
export function valueOf(cell: Cell, texts: SharedTexts): WrittenValue {
  const value = shownValue(cell), worked = cell.formula !== undefined || cell.spilledFrom !== undefined
  if (value === null) return { type: undefined, value: undefined }
  if (typeof value === 'number') return Number.isFinite(value) ? { type: undefined, value: String(value === 0 ? 0 : value) } : { type: 'e', value: '#NUM!' }
  if (typeof value === 'boolean') return { type: 'b', value: value ? '1' : '0' }
  if (typeof value === 'object') return { type: 'e', value: errorsInFiles.has(value.error) ? value.error : '#VALUE!' }
  if (worked) return value.length > longestText ? { type: 'e', value: '#VALUE!' } : { type: 'str', value: escapeText(writeEscaped(value)) }
  return { type: 's', value: String(texts.numberOf(value.length > longestText ? value.slice(0, longestText) : value, value.length > longestText ? undefined : cell.rich)) }
}
