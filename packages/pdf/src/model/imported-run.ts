import { taking, type Context, lastingId, lastingText, record, refuse } from '@office/core'
import type { Matrix } from '@office/draw'
import { Schema } from 'effect'

export const RunId = lastingId('PdfRun', 'r_')
export type RunId = typeof RunId.Type
export const Literal = lastingText('PdfLiteral', 4096, /^[ -~]+$/)
export type Literal = typeof Literal.Type
const edit = taking({
  runId: RunId,
  start: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(4095)),
  end: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(4096)),
  replacement: Literal,
})
export const EditText = record({ ...edit.fields, revision: Schema.Natural })
export type EditText = typeof EditText.Encoded
export const RunUpdate = record({ runId: RunId, before: Literal, after: Literal })
export type RunUpdate = typeof RunUpdate.Type
export interface ImportedRun {
  readonly runId: RunId
  readonly page: number
  readonly size: number
  readonly text: Literal
  readonly font: string
}
export interface SourceRun extends ImportedRun {
  readonly matrix: Matrix
  readonly unit: number
  readonly x: number
  readonly y: number
  readonly ascent: number
  readonly descent: number
  readonly widths: ReadonlyMap<number, number>
}
export interface RunReader {
  readonly limited: boolean
  readonly runs: ReadonlyMap<RunId, SourceRun>
  readonly changes: ReadonlyMap<RunId, Literal>
}
export interface RunWriter extends RunReader {
  readonly rewrite: (updates: readonly RunUpdate[]) => void
  readonly supportsRuns?: (updates: readonly RunUpdate[]) => boolean
}
export interface RunState {
  readonly imported?: RunWriter | undefined
}
export function currentRuns({ imported }: RunState, revision: number, context: Context) {
  if (imported === undefined) {
    context.leaveToServer?.()
    return refuse('unsupported', 'Use a PDF with editable imported text')
  }
  return revision === context.baseRevision ? imported : refuse('changed_since', 'Use the revision of the PDF you read')
}
export function checkUpdates({ imported }: RunState, updates: readonly RunUpdate[]) {
  if (imported === undefined) return refuse('unsupported', 'Imported text editing is unavailable')
  const seen = new Set<RunId>()
  for (const change of updates) {
    if (seen.has(change.runId)) return refuse('invalid', 'Group all replacements in each run')
    seen.add(change.runId)
    const failure = checkRun(imported, change)
    if (failure !== undefined) return failure
  }
  return imported.supportsRuns?.(updates) === false
    ? refuse('unsupported', 'Cannot safely rewrite this PDF text')
    : undefined
}

export function editableText({ runs, changes }: RunReader): readonly ImportedRun[] {
  return Array.from(runs.values(), ({ runId, page, size, text, font }) => ({
    runId,
    page,
    size,
    text: changes.get(runId) ?? text,
    font,
  }))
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

function checkRun(state: RunReader, { runId, before, after }: RunUpdate) {
  const run = state.runs.get(runId)
  if (run === undefined) return refuse('deleted', 'That editable run no longer exists')
  if ((state.changes.get(runId) ?? run.text) !== before) return refuse('changed_since', 'The imported text changed')
  const total = width(run, after)
  if (after.length !== before.length || total === undefined || total !== width(run, before))
    return refuse('unsupported', 'Use mapped characters with the same total advance')
  return undefined
}
