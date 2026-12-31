import { taking, readAs, isRefusal, nonEmpty, record, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { quad, type Quad } from './glyph.ts'
import { Literal, RunId, RunUpdate, width, type RunReader, type SourceRun } from './imported-run.ts'

const text = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256), Schema.isPattern(/^[ -~]+$/))
const options = taking({
  query: text,
  replacement: text,
  policy: Schema.Literals(['next', 'all']),
  caseSensitive: Schema.optional(Schema.Boolean),
  from: Schema.optional(
    record({
      runId: RunId,
      offset: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(4096)),
    }),
  ),
})
export const ReplaceQuery = options
export type ReplaceQuery = typeof ReplaceQuery.Encoded
const n = Schema.Finite,
  rectangle = Schema.Tuple([n, n, n, n, n, n, n, n])
export const hit = record({
  runId: RunId,
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  start: Schema.Natural,
  end: Schema.Int.check(Schema.isGreaterThan(0)),
  text,
  font: Schema.String.check(Schema.isMaxLength(32)),
  size: n,
  advance: n,
  quads: Schema.Array(rectangle).check(Schema.isMinLength(1), Schema.isMaxLength(256)),
})
type Hit = typeof hit.Type
const reviewed = taking({
  ...options.fields,
  scope: Schema.Literal('imported'),
  hits: Schema.Array(hit).check(Schema.isMinLength(1), Schema.isMaxLength(1024)),
})
export const ReplacePlan = taking({ ...reviewed.fields, revision: Schema.Natural })
export type ReplacePlan = typeof ReplacePlan.Encoded
export const Batch = nonEmpty(RunUpdate).check(Schema.makeFilter((updates) => updates.length <= 1024))
export type Batch = typeof Batch.Type

function positions(run: SourceRun, value: string): readonly Quad[] {
  const { size, matrix, y } = run
  const top = y + (run.ascent * size) / 1000,
    bottom = y + (run.descent * size) / 1000
  let x = run.x
  return Array.from(value, (char) => {
    const advance = run.widths.get(char.charCodeAt(0))
    if (advance === undefined) throw new Error('Unmapped checked PDF character')
    const left = x
    x += (advance * size) / 1000
    return quad(matrix, { left, right: x, top, bottom })
  })
}

export function selectHits(
  state: RunReader,
  request: typeof ReplaceQuery.Type,
): readonly Hit[] | Refusal<'invalid' | 'deleted' | 'unsupported'> {
  if (state.limited) return refuse('unsupported', 'This PDF exceeds the imported text discovery budget')
  const { query, policy, replacement, from } = request
  if (query.length !== replacement.length) return refuse('unsupported', 'Keep the original character count')
  if (from !== undefined && policy !== 'next') return refuse('invalid', 'Only replace next takes a starting position')
  const fold = (value: string) => (request.caseSensitive ? value : value.toLowerCase())
  const needle = fold(query),
    results: Hit[] = []
  let started = from === undefined,
    remaining = 8192
  for (const run of state.runs.values()) {
    const { runId, page, font, size } = run
    const value = state.changes.get(runId) ?? run.text
    let offset = 0
    if (!started && from !== undefined) {
      if (from.runId !== runId) continue
      if (from.offset > value.length) return refuse('invalid', 'Choose an offset inside the starting run')
      offset = from.offset
      started = true
    }
    const line = fold(value),
      first = line.indexOf(needle, offset)
    if (first < 0) continue
    const glyphs = positions(run, value),
      units = width(run, replacement)
    for (let start = first; start >= 0;) {
      const end = start + needle.length,
        next = line.indexOf(needle, start + 1)
      if (next >= 0 && next < end) return refuse('invalid', 'Choose a query without overlapping matches')
      const found = value.slice(start, end)
      if (units === undefined || units !== width(run, found))
        return refuse('unsupported', 'Replacement must preserve every selected font mapping and advance')
      remaining -= needle.length
      if (remaining < 0 || results.length >= 1024) return refuse('unsupported', 'Narrow the replacement query')
      results.push({
        runId,
        page,
        start,
        end,
        text: found,
        font,
        size,
        advance: (units * size * run.unit) / 1000,
        quads: glyphs.slice(start, end),
      })
      if (policy === 'next') return results
      start = next
    }
  }
  if (!started) return refuse('deleted', 'The starting run no longer exists')
  return results.length === 0 ? refuse('invalid', 'No eligible imported text matches the query') : results
}

export function resolveBatch(state: RunReader, request: typeof ReplacePlan.Type) {
  const matches = selectHits(state, request)
  if (isRefusal(matches)) return matches
  if (JSON.stringify(matches) !== JSON.stringify(request.hits))
    return refuse('changed_since', 'Review the current PDF matches before applying')
  const updates: RunUpdate[] = []
  let index = 0
  while (index < matches.length) {
    const id = matches[index]?.runId
    if (id === undefined) return refuse('invalid', 'Choose a replacement target')
    const before = state.changes.get(id) ?? state.runs.get(id)?.text
    if (before === undefined) return refuse('deleted', 'The selected run no longer exists')
    let at = 0,
      result = '',
      item = matches[index]
    while (item !== undefined && item.runId === id) {
      result += before.slice(at, item.start) + request.replacement
      at = item.end
      item = matches[++index]
    }
    updates.push({ runId: id, before, after: Schema.decodeUnknownSync(Literal)(result + before.slice(at)) })
  }
  return Schema.decodeUnknownSync(Batch)(updates)
}

const prefix = 'pdf.replace '
const invalid = () => refuse('invalid', 'Use printable text and choose next or all imported matches')
export function pdfReplace(request: ReplaceQuery): { readonly what: 'object'; readonly place: string } | Refusal {
  const parsed = readAs(ReplaceQuery, request)
  return Result.isSuccess(parsed) ? { what: 'object', place: prefix + JSON.stringify(parsed.success) } : invalid()
}
export function replacementAt(place: string) {
  if (!place.startsWith(prefix) || place.length > 2000) return invalid()
  try {
    const parsed = readAs(ReplaceQuery, JSON.parse(place.slice(prefix.length)))
    return Result.isSuccess(parsed) ? parsed.success : invalid()
  } catch (error) {
    if (error instanceof SyntaxError) return invalid()
    throw error
  }
}
