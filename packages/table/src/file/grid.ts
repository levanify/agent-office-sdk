import { lastingText, record, refuse } from '@office/core'
import { bytesOfText, strictUtf8 } from '@office/ooxml'
import { z } from 'zod'
import { fieldId } from '../model/contact.ts'
import { tableId } from '../model/records.ts'

const fields = z.array(fieldId).min(1).max(256).refine(ids => new Set(ids).size === ids.length).readonly()
const section = record({ label: lastingText('SectionLabel', 256, /\S/).refine(text => text.isWellFormed()), fields })
export const gridSpec = record({
  version: z.literal(1), table: tableId, columns: fields, frozen: z.int().nonnegative(),
  detail: z.array(section).min(1).max(64).readonly().optional(),
}).refine(spec => {
  const labels = spec.detail?.map(s => s.label) ?? []
  const selected = spec.detail?.flatMap(s => s.fields) ?? []
  return spec.frozen <= spec.columns.length && new Set(labels).size === labels.length && new Set(selected).size === selected.length
})
export type GridSpec = z.input<typeof gridSpec>
export function saveGrid(grid: z.output<typeof gridSpec>) {
  return bytesOfText(JSON.stringify(grid))
}
export function readGrid(bytes: Uint8Array) {
  const text = strictUtf8(bytes)
  if (text === undefined) return refuse('invalid', 'Supply a UTF-8 grid layout')
  try {
    const result = gridSpec.safeParse(JSON.parse(text))
    return result.success ? result.data : refuse('invalid', 'Supply a version 1 grid layout')
  } catch (error) {
    if (error instanceof SyntaxError) return refuse('invalid', 'Supply valid layout JSON')
    throw error
  }
}
