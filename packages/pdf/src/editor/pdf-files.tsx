import { address, readAs, actions, type FileHost } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Result, Schema } from 'effect'
import type { PdfDocument } from '../model/pdf-document.ts'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly revision: number
  readonly ready: boolean
}
interface Review {
  readonly sources: readonly { readonly id: string; readonly revision: number; readonly pages: string }[]
  readonly outputs: readonly { readonly name: string; readonly count: number }[]
  readonly filename: string
  readonly input: typeof actions.download.input.Type
}
interface Form {
  readonly mode: string
  readonly name: string
  readonly entries: string
  readonly selected: string
  readonly parts: string
}
const pageList = Schema.Struct({
  revision: Schema.Int,
  next: Schema.optional(Schema.String),
  objects: Schema.Array(
    Schema.Struct({ id: Schema.String, pdf: Schema.Struct({ page: Schema.Int.check(Schema.isGreaterThan(0)) }) }),
  ).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
})
const result = Schema.Struct({
  url: address('https?'),
  pdfOutput: Schema.Array(Schema.Struct({ omitted: Schema.Natural })),
})
const lines = (text: string) =>
  text
    .split('\n')
    .map((line) => line.trim())
    .filter((line) => line.length > 0)
async function source(host: Props['host'], id: string) {
  const pages: string[] = []
  let after: string | undefined
  let revision: number | undefined
  do {
    const part = await host.ask(
      'fetch',
      { id, what: 'object', place: 'pdf.pages', limit: 64, ...(after === undefined ? {} : { after }) },
      pageList,
    )
    if (revision !== undefined && part.revision !== revision) throw Error('A source changed. Review the files again.')
    revision = part.revision
    for (const object of part.objects) {
      if (object.pdf.page !== pages.length + 1 || pages.length >= 10000)
        throw Error('Could not read the whole page list.')
      pages.push(object.id)
    }
    after = part.next
  } while (after !== undefined)
  return { id, revision, pages }
}
function selection(text: string, ids: readonly string[], used = new Set<string>()) {
  const pages: string[] = []
  const value = text.trim().length === 0 ? '1-' + ids.length : text.trim()
  for (const item of value.split(',')) {
    const match = /^([1-9][0-9]*)(?:-([1-9][0-9]*))?$/.exec(item.trim())
    if (!match) throw Error('Enter page numbers or ranges such as 2, 4-6.')
    const first = Number(match[1]),
      end = Number(match[2] ?? first)
    if (first > end || end > ids.length) throw Error('Choose pages from 1 to ' + ids.length + '.')
    for (let i = first; i <= end; i++) {
      const id = ids[i - 1]
      if (id === undefined) throw Error('Review the file again.')
      if (used.has(id)) throw Error('Choose each page only once.')
      used.add(id)
      if (used.size > 512) throw Error('Choose up to 512 pages.')
      pages.push(id)
    }
  }
  return pages
}
async function review({ host, revision }: Props, form: Form): Promise<Review> {
  const { id } = host.view()
  const { mode, name } = form
  const main = await source(host, id)
  if (main.revision !== revision) throw Error('This PDF changed. Review the files again.')
  const sources = [],
    outputs = []
  let filename: string
  let pdfJob: NonNullable<Review['input']['pdfJob']>
  if (mode === 'combine') {
    const entries = lines(form.entries)
    if (entries.length === 0 || entries.length > 7) throw Error('Add one to seven more PDFs.')
    const pages = selection(form.selected, main.pages)
    let count = pages.length
    const files = []
    sources.push({ id, revision, pages: form.selected.trim().length === 0 ? 'all' : form.selected.trim() })
    for (const line of entries) {
      const [other = '', wanted = '', ...extra] = line.split('=').map((item) => item.trim())
      if (other.length === 0 || extra.length > 0 || sources.some((s) => s.id === other))
        throw Error('Enter each additional PDF ID once.')
      const doc = await source(host, other)
      const included = selection(wanted, doc.pages)
      count += included.length
      if (count > 512) throw Error('Choose up to 512 pages.')
      sources.push({ id: other, revision: doc.revision, pages: wanted.length === 0 ? 'all' : wanted })
      files.push({ id: other, revision: doc.revision, pages: included })
    }
    filename = name + '.pdf'
    outputs.push({ name: filename, count })
    pdfJob = { action: 'pdf.combine', name, revision, pages, files }
  } else {
    const parts = mode === 'zip' ? lines(form.parts) : [name + ' = ' + form.selected]
    if (parts.length === 0 || parts.length > 16) throw Error('Choose one to sixteen named parts.')
    const used = new Set<string>()
    const partitions = parts.map((line) => {
      const [stem = '', wanted = '', ...extra] = line.split('=').map((item) => item.trim())
      if (stem.length === 0 || wanted.length === 0 || extra.length > 0)
        throw Error('Enter each part as a name, an equals sign and page numbers.')
      const pages = selection(wanted, main.pages, used)
      outputs.push({ name: stem + '.pdf', count: pages.length })
      return { name: stem, pages }
    })
    if (new Set(partitions.map((item) => item.name.toLowerCase())).size !== parts.length)
      throw Error('Use distinct output names.')
    sources.push({ id, revision, pages: parts.join(' · ') })
    filename = name + (mode === 'zip' ? '.zip' : '.pdf')
    pdfJob = { action: 'pdf.split', name, revision, partitions, output: mode === 'zip' ? 'zip' : 'pdf' }
  }
  const parsed = readAs(actions.download.input, { id, format: 'pdf', pdfJob })
  if (Result.isFailure(parsed)) throw Error('Use a simple output name without a path or extension.')
  return { sources, outputs, filename, input: parsed.success }
}
type Progress =
  | { readonly state: 'closed' | 'editing' | 'reading' }
  | { readonly state: 'ready' | 'building'; readonly review: Review }
  | { readonly state: 'download'; readonly review: Review; readonly url: string; readonly omitted: number }
  | { readonly state: 'error'; readonly message: string }
export function PdfFiles(props: Props): ReactNode {
  const [form, set] = useState<Form>({ mode: 'combine', name: 'Pages', entries: '', selected: '', parts: '' })
  const [step, go] = useState<Progress>({ state: 'closed' })
  const busy = step.state === 'reading' || step.state === 'building'
  const change = (update: Partial<Form>) => {
    set({ ...form, ...update })
    go({ state: 'editing' })
  }
  const report = (error: unknown) =>
    go({ state: 'error', message: error instanceof Error ? error.message : 'Could not prepare the PDF.' })
  const run = async () => {
    try {
      if (step.state === 'ready') {
        go({ state: 'building', review: step.review })
        const { url, pdfOutput } = await props.host.ask('download', step.review.input, result)
        go({ state: 'download', review: step.review, url, omitted: pdfOutput.reduce((n, r) => n + r.omitted, 0) })
      } else {
        go({ state: 'reading' })
        go({ state: 'ready', review: await review(props, form) })
      }
    } catch (error) {
      report(error)
    }
  }
  const closed = step.state === 'closed'
  return (
    <>
      <button
        type="button"
        disabled={busy || !props.ready}
        aria-expanded={!closed}
        onClick={() => go({ state: closed ? 'editing' : 'closed' })}
      >
        Combine or split
      </button>
      {closed ? null : (
        <section aria-label="PDF files">
          <fieldset disabled={busy || !props.ready}>
            <legend>Make a copy from selected pages</legend>
            <label>
              PDF task{' '}
              <select value={form.mode} onChange={(e) => change({ mode: e.currentTarget.value })}>
                <option value="combine">Combine PDFs</option>
                <option value="pdf">Extract pages</option>
                <option value="zip">Split into a ZIP</option>
              </select>
            </label>
            <label>
              Output name{' '}
              <input maxLength={64} value={form.name} onChange={(e) => change({ name: e.currentTarget.value })} />
            </label>
            {form.mode === 'zip' ? (
              <label>
                Named parts{' '}
                <textarea
                  rows={3}
                  maxLength={10000}
                  placeholder={'Cover = 1\nBody = 2-4'}
                  value={form.parts}
                  onChange={(e) => change({ parts: e.currentTarget.value })}
                />
              </label>
            ) : (
              <label>
                Pages in this PDF{' '}
                <input
                  maxLength={4000}
                  placeholder={form.mode === 'combine' ? 'All pages' : '1, 3-5'}
                  value={form.selected}
                  onChange={(e) => change({ selected: e.currentTarget.value })}
                />
              </label>
            )}
            {form.mode === 'combine' ? (
              <label>
                Additional PDFs{' '}
                <textarea
                  rows={3}
                  maxLength={10000}
                  placeholder="One file ID per line, optionally followed by = 1, 3-5"
                  value={form.entries}
                  onChange={(e) => change({ entries: e.currentTarget.value })}
                />
              </label>
            ) : null}
            <button type="button" onClick={() => void run()}>
              {step.state === 'ready' ? 'Prepare download' : 'Review files'}
            </button>
          </fieldset>
          {busy ? (
            <span role="status">{step.state === 'reading' ? 'Reading page lists…' : 'Preparing files…'}</span>
          ) : null}
          {step.state === 'error' ? <span role="alert">{step.message}</span> : null}
          {'review' in step ? (
            <div>
              {step.review.sources.map((item) => (
                <div key={item.id}>
                  {item.id} · Revision {item.revision} · pages {item.pages}
                </div>
              ))}
              {step.review.outputs.map((item) => (
                <div key={item.name}>
                  {item.name} · {item.count} {item.count === 1 ? 'page' : 'pages'}
                </div>
              ))}
            </div>
          ) : null}
          {step.state === 'download' ? (
            <div>
              {step.omitted > 0 ? <span>{step.omitted} links to excluded pages were removed.</span> : null}
              <a href={step.url} download={step.review.filename} referrerPolicy="no-referrer">
                Download {step.review.filename}
              </a>
            </div>
          ) : null}
        </section>
      )}
    </>
  )
}
