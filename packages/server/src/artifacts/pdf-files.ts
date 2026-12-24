import { isRefusal, refuse, type actions, type Refusal } from '@office/core'
import { packFiles } from '@office/ooxml'
import type { PdfCopies } from '@office/pdf'
import type { z } from 'zod'
import type { Paper } from './file-tasks.ts'

type Job = NonNullable<z.output<typeof actions.download.input>['pdfJob']>
type Output = NonNullable<z.output<typeof actions.download.reply>['pdfOutput']>
interface Source {
  readonly id: string
  readonly revision: number
}
export interface PdfInputs {
  readonly of: Paper
  readonly others: readonly Paper[]
  readonly sources: readonly Source[]
  readonly job: Job
}
export interface PdfFiles {
  readonly bytes: Uint8Array
  readonly type: string
  readonly name: string
  readonly output: Output
}
const mostBytes = 48 * 1024 * 1024
const malformed = () => refuse('invalid', 'Choose distinct current PDF files and page selections')
export function pdfFiles(
  { of, others, sources, job }: PdfInputs,
  save: (paper: Paper) => Uint8Array,
  copies: PdfCopies | undefined,
): PdfFiles | Refusal {
  const papers = [of, ...others]
  if (
    papers.length !== sources.length ||
    papers.some((paper, index) => paper.type !== 'pdf' || paper.revision !== sources[index]?.revision)
  )
    return malformed()
  if (copies === undefined) return refuse('unsupported', 'This PDF provider cannot copy pages')
  const first = save(of)
  if (job.action === 'pdf.combine') {
    if (others.length !== job.files.length) return malformed()
    let total = first.length
    const inputs = [{ bytes: first, pages: job.pages }]
    for (const [index, paper] of others.entries()) {
      const bytes = save(paper)
      total += bytes.length
      if (total > mostBytes) return refuse('unsupported', 'Choose smaller PDF files, up to 48 MiB in all')
      inputs.push({ bytes, pages: job.files[index]?.pages })
    }
    const result = copies.combine(inputs)
    if (isRefusal(result)) return result
    const pages = []
    for (const { source, page } of result.lineage) {
      const origin = sources[source]
      if (!origin) return malformed()
      pages.push({ ...origin, page })
    }
    const name = job.name + '.pdf'
    return { name, type: 'application/pdf', bytes: result.bytes, output: [{ name, pages, omitted: result.omitted }] }
  }
  const origin = sources[0]
  if (!origin || others.length > 0) return malformed()
  const results = copies.split(
    first,
    job.partitions.map((part) => part.pages),
  )
  if (isRefusal(results)) return results
  const files = [],
    output = []
  for (const [index, item] of results.entries()) {
    const part = job.partitions[index]
    if (!part) return malformed()
    const name = part.name + '.pdf'
    files.push({ path: name, bytes: item.bytes, squeeze: false })
    output.push({ name, pages: item.lineage.map(({ page }) => ({ ...origin, page })), omitted: item.omitted })
  }
  const only = files[0]
  if (!only) return malformed()
  return job.output === 'zip'
    ? { name: job.name + '.zip', type: 'application/zip', bytes: packFiles(files), output }
    : { name: only.path, type: 'application/pdf', bytes: only.bytes, output }
}
