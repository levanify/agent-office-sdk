import { isRefusal, placeFrom, refuse, type Place, type Refusal } from '@office/core'
import { editText, replacementAt, type PdfReader, type ImportedRun } from '@office/pdf'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

export const runHints =
  'Use object with pdf.runs 1 to read visible editable runs. Supply editText with revision, runId, zero-based start, exclusive end and replacement. For reviewed changes use object with pdf.replace {"query":"A","replacement":"B","policy":"all"}. Choose next or all and follow next. Supply replaceText with scope imported, revision, the same query options and all reviewed hit objects. Preserve character count and total advance.'
function importedAt(reader: PdfReader, id: string) {
  const runs = reader.editableText()
  return isRefusal(runs) ? undefined : runs.find((run) => run.runId === id)
}
export function runAddress(reader: PdfReader, id: string) {
  const run = importedAt(reader, id)
  return run === undefined ? undefined : placeFrom('page ' + run.page)
}
export function runMark(reader: PdfReader, id: string) {
  const run = importedAt(reader, id)
  return run === undefined ? undefined : printOfContent(run)
}
function describe(reader: PdfReader, page: number) {
  const view = reader.navigate({ page, zoom: 1 })
  return isRefusal(view)
    ? view
    : { page, width: view.frame.width, height: view.frame.height, matrix: view.matrix, warnings: [] }
}
export function readImported(reader: PdfReader, ask: ReadAsk, place: string): ReadPart | Refusal {
  if (ask.what !== 'object') return refuse('invalid', 'Use object for imported PDF text')
  const runs = reader.editableText()
  if (isRefusal(runs)) return runs
  const marks = new Map<Place, string>()
  if (place.startsWith('pdf.runs ')) {
    const page = Number(place.slice(9))
    if (!/^pdf\.runs [1-9][0-9]*$/.test(place) || page > reader.count || ask.after !== undefined)
      return refuse('invalid', 'Choose an existing page for imported text')
    const frame = describe(reader, page)
    if (isRefusal(frame)) return frame
    const objects = runs
      .filter((run) => run.page === page)
      .map((run) => {
        marks.set(placeFrom(run.runId), printOfContent(run))
        const { text, font, size } = run
        return { id: run.runId, kind: 'imported', place: 'page ' + page, pdf: { ...frame, run: { text, font, size } } }
      })
    return { objects, marks }
  }
  const query = replacementAt(place)
  if (isRefusal(query)) return query
  const matches = reader.previewReplace(query)
  if (isRefusal(matches)) return matches
  const start = Number(ask.after ?? 0)
  if (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= matches.length))
    return refuse('invalid', 'Use the PDF preview continuation')
  const end = Math.min(matches.length, start + ask.limit, start + Math.max(1, Math.floor(1000 / query.query.length)))
  const index = new Map(runs.map((run) => [String(run.runId), run]))
  const objects = []
  for (const hit of matches.slice(start, end)) {
    const item = index.get(hit.runId)
    if (item === undefined) return refuse('changed_since', 'Preview the current PDF')
    const frame = describe(reader, hit.page)
    if (isRefusal(frame)) return frame
    marks.set(placeFrom(hit.runId), printOfContent(item))
    objects.push({ id: hit.runId, kind: 'replacement', place: 'page ' + hit.page, pdf: { ...frame, hit } })
  }
  return { objects, marks, ...(end < matches.length ? { next: String(end) } : {}) }
}
function summary(item: ImportedRun) {
  return {
    place: placeFrom(item.runId),
    shownAt: placeFrom('page ' + item.page),
    text: 'Updated imported PDF text',
    wrote: true as const,
  }
}
export function runSummary(reader: PdfReader, written: ReadonlySet<string>) {
  if (!Array.from(written).some((id) => id.startsWith('r_'))) return []
  const runs = reader.editableText()
  return isRefusal(runs) ? [] : runs.filter((item) => written.has(item.runId)).map(summary)
}
export function runDifferences(before: PdfReader, after: PdfReader) {
  const old = before.editableText()
  const latest = after.editableText()
  if (isRefusal(old) || isRefusal(latest)) return []
  const original = new Map(old.map((item) => [item.runId, item.text]))
  return latest.flatMap((item) => {
    if (original.get(item.runId) === item.text) return []
    const { place, text } = summary(item)
    return [{ place, category: editText.name, detail: text }]
  })
}
