import { lastingId, lastingText, record } from '@office/core'
import { z } from 'zod'

export const RunId = lastingId('PdfRun', 'r_')
export type RunId = z.infer<typeof RunId>
export const Literal = lastingText('PdfLiteral', 4096, /^[ -~]+$/)
export type Literal = z.infer<typeof Literal>
const edit = z.strictObject({ runId: RunId, start: z.int().min(0).max(4095), end: z.int().min(1).max(4096), replacement: Literal })
export const RunChange = edit.readonly()
export const EditText = edit.extend({ revision: z.int().nonnegative() }).readonly()
export type EditText = z.input<typeof EditText>
export const RunUpdate = record({ runId: RunId, before: Literal, after: Literal })
export type RunUpdate = z.infer<typeof RunUpdate>
export interface ImportedRun {
  readonly runId: RunId
  readonly page: number
  readonly size: number
  readonly text: Literal
  readonly font: string
}
export interface SourceRun extends ImportedRun {
  readonly widths: ReadonlyMap<number, number>
}
export interface RunReader {
  readonly runs: ReadonlyMap<RunId, SourceRun>
  readonly changes: ReadonlyMap<RunId, Literal>
}
export interface RunWriter extends RunReader {
  readonly rewrite: (update: RunUpdate) => void
}

export function editableText({ runs, changes }: RunReader): readonly ImportedRun[] {
  return Array.from(runs.values(), ({ runId, page, size, text, font }) => ({ runId, page, size, text: changes.get(runId) ?? text, font }))
}

export function width(run: SourceRun, value: string): number | undefined {
  let total = 0
  for (const char of value) {
    const advance = run.widths.get(char.charCodeAt(0))
    if (advance === undefined) return undefined
    total += advance
  }
  return total
}
