import { Effect } from 'effect'
import { isRefusal, refuse, type actions } from '@office/core'
import { needs } from '../access/roles.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { paperOf } from '../artifacts/paper.ts'
type Input = typeof actions.download.input.Type
type Job = NonNullable<Input['pdfJob']>
const invalid = () => refuse('invalid', 'Use current PDFs with distinct file IDs and distinct output names')
function valid(name: string) {
  return !name.endsWith(' ') && !/^(?:con|prn|aux|nul|com[0-9]|lpt[0-9])$/i.test(name)
}
export function validJob(input: Input, job: Job) {
  if (
    input.draft !== undefined ||
    input.after !== undefined ||
    input.revision !== undefined ||
    input.width !== undefined ||
    input.slides !== undefined ||
    input.place !== undefined ||
    input.toRefresh ||
    input.numbersOnly ||
    input.format !== 'pdf' ||
    !valid(job.name)
  )
    return false
  if (job.action === 'pdf.combine')
    return new Set([input.id, ...job.files.map((f) => f.id)]).size === job.files.length + 1
  const parts = job.partitions
  return (
    (job.output === 'zip' || parts.length === 1) &&
    parts.every((part) => valid(part.name)) &&
    new Set(parts.map((part) => part.name.toLowerCase())).size === parts.length
  )
}
export const pdfExport = Effect.fn('pdfExport')(function* (work: Work, primary: About, job: Job) {
  const sources = [{ id: primary.row.id, revision: job.revision }]
  if (job.action === 'pdf.combine') for (const { id, revision } of job.files) sources.push({ id, revision })
  const others: About[] = []
  for (const { id, revision } of sources) {
    const file = id === primary.row.id ? primary : yield* work.about(id)
    if (isRefusal(file)) return file
    const denied = needs(file.role, 'editor')
    if (denied) return denied
    if (file.row.gone) return refuse('deleted', 'Choose current PDF files outside the bin')
    if (file.row.type !== 'pdf') return invalid()
    if (file.row.revision !== revision) return refuse('changed_since', 'Read the current PDF pages before exporting')
    if (file !== primary) others.push(file)
  }
  const result = yield* work.apart('pdfFiles', JSON.stringify([sources, job]), () =>
    Effect.gen(function* () {
      const of = yield* paperOf(work, primary)
      const more = []
      let remaining = 48 * 1024 * 1024 - of.snapshot.length - of.changes.reduce((n, c) => n + c.length, 0)
      for (const about of others) {
        const file = yield* paperOf(work, about)
        remaining -= file.snapshot.length + file.changes.reduce((n, c) => n + c.length, 0)
        if (remaining < 0) return refuse('unsupported', 'Choose smaller PDF sources')
        more.push(file)
      }
      return { takes: { of, others: more, sources, job }, revision: primary.row.revision }
    }),
  )
  if (isRefusal(result)) return result
  return { ...result.made, revision: result.revision, sources, links: [], notCurrent: [] }
})
