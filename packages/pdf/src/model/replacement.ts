import { isRefusal, nonEmpty, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { quad, type Quad } from './glyph.ts'
import { Literal, RunId, RunUpdate, width, type RunReader, type SourceRun } from './imported-run.ts'

const text = z
  .string()
  .min(1)
  .max(256)
  .regex(/^[ -~]+$/)
const options = z.strictObject({
  query: text,
  replacement: text,
  policy: z.enum(['next', 'all']),
  caseSensitive: z.boolean().optional(),
  from: record({ runId: RunId, offset: z.int().min(0).max(4096) }).optional(),
})
export const ReplaceQuery = options.readonly()
export type ReplaceQuery = z.input<typeof ReplaceQuery>
const n = z.number(),
  rectangle = z.tuple([n, n, n, n, n, n, n, n]).readonly()
export const hit = record({
  runId: RunId,
  page: z.int().positive(),
  start: z.int().nonnegative(),
  end: z.int().positive(),
  text,
  font: z.string().max(32),
  size: n,
  advance: n,
  quads: z.array(rectangle).min(1).max(256).readonly(),
})
type Hit = z.infer<typeof hit>
const reviewed = options.extend({ scope: z.literal('imported'), hits: z.array(hit).min(1).max(1024).readonly() })
export const ReplacePlan = reviewed.extend({ revision: z.int().nonnegative() }).readonly()
export type ReplacePlan = z.input<typeof ReplacePlan>
export const Batch = nonEmpty(RunUpdate).refine((updates) => updates.length <= 1024)
export type Batch = z.infer<typeof Batch>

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
  request: z.infer<typeof ReplaceQuery>,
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

export function resolveBatch(state: RunReader, request: z.infer<typeof ReplacePlan>) {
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
    updates.push({ runId: id, before, after: Literal.parse(result + before.slice(at)) })
  }
  return Batch.parse(updates)
}

const prefix = 'pdf.replace '
const invalid = () => refuse('invalid', 'Use printable text and choose next or all imported matches')
export function pdfReplace(request: ReplaceQuery): { readonly what: 'object'; readonly place: string } | Refusal {
  const parsed = ReplaceQuery.safeParse(request)
  return parsed.success ? { what: 'object', place: prefix + JSON.stringify(parsed.data) } : invalid()
}
export function replacementAt(place: string) {
  if (!place.startsWith(prefix) || place.length > 2000) return invalid()
  try {
    const parsed = ReplaceQuery.safeParse(JSON.parse(place.slice(prefix.length)))
    return parsed.success ? parsed.data : invalid()
  } catch (error) {
    if (error instanceof SyntaxError) return invalid()
    throw error
  }
}
