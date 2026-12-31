import { asked, beginWith, notDone, type Asked, NotDone } from '@office/draw/editor/effect'
import { address, readAs, actions, type FileHost } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Effect, Result, Schema } from 'effect'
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
function source(host: Props['host'], id: string) {
  return Effect.gen(function* () {
    const pages: string[] = []
    let after: string | undefined
    let revision: number | undefined
    do {
      const part = yield* asked(() =>
        host.ask(
          'fetch',
          { id, what: 'object', place: 'pdf.pages', limit: 64, ...(after === undefined ? {} : { after }) },
          pageList,
        ),
      )
      if (revision !== undefined && part.revision !== revision)
        return yield* notDone('A source changed. Review the files again.')
      revision = part.revision
      for (const object of part.objects) {
        if (object.pdf.page !== pages.length + 1 || pages.length >= 10000)
          return yield* notDone('Could not read the whole page list.')
        pages.push(object.id)
      }
      after = part.next
    } while (after !== undefined)
    return { id, revision, pages }
  })
}
const wrong = (message: string) => Result.fail(new NotDone({ message }))
function selection(
  text: string,
  ids: readonly string[],
  used = new Set<string>(),
): Result.Result<readonly string[], NotDone> {
  const pages: string[] = []
  const value = text.trim().length === 0 ? '1-' + ids.length : text.trim()
  for (const item of value.split(',')) {
    const match = /^([1-9][0-9]*)(?:-([1-9][0-9]*))?$/.exec(item.trim())
    if (!match) return wrong('Enter page numbers or ranges such as 2, 4-6.')
    const first = Number(match[1]),
      end = Number(match[2] ?? first)
    if (first > end || end > ids.length) return wrong('Choose pages from 1 to ' + ids.length + '.')
    for (let i = first; i <= end; i++) {
      const id = ids[i - 1]
      if (id === undefined) return wrong('Review the file again.')
      if (used.has(id)) return wrong('Choose each page only once.')
      used.add(id)
      if (used.size > 512) return wrong('Choose up to 512 pages.')
      pages.push(id)
    }
  }
  return Result.succeed(pages)
}
function review({ host, revision }: Props, form: Form): Asked<Review> {
  return Effect.gen(function* () {
    const { id } = host.view()
    const { mode, name } = form
    const main = yield* source(host, id)
    if (main.revision !== revision) return yield* notDone('This PDF changed. Review the files again.')
    const sources = [],
      outputs = []
    let filename: string
    let pdfJob: NonNullable<Review['input']['pdfJob']>
    if (mode === 'combine') {
      const entries = lines(form.entries)
      if (entries.length === 0 || entries.length > 7) return yield* notDone('Add one to seven more PDFs.')
      const pages = yield* Effect.fromResult(selection(form.selected, main.pages))
      let count = pages.length
      const files = []
      sources.push({ id, revision, pages: form.selected.trim().length === 0 ? 'all' : form.selected.trim() })
      for (const line of entries) {
        const [other = '', wanted = '', ...extra] = line.split('=').map((item) => item.trim())
        if (other.length === 0 || extra.length > 0 || sources.some((s) => s.id === other))
          return yield* notDone('Enter each additional PDF ID once.')
        const doc = yield* source(host, other)
        const included = yield* Effect.fromResult(selection(wanted, doc.pages))
        count += included.length
        if (count > 512) return yield* notDone('Choose up to 512 pages.')
        sources.push({ id: other, revision: doc.revision, pages: wanted.length === 0 ? 'all' : wanted })
        files.push({ id: other, revision: doc.revision, pages: included })
      }
      filename = name + '.pdf'
      outputs.push({ name: filename, count })
      pdfJob = { action: 'pdf.combine', name, revision, pages, files }
    } else {
      const parts = mode === 'zip' ? lines(form.parts) : [name + ' = ' + form.selected]
      if (parts.length === 0 || parts.length > 16) return yield* notDone('Choose one to sixteen named parts.')
      const used = new Set<string>()
      const partitions = []
      for (const line of parts) {
        const [stem = '', wanted = '', ...extra] = line.split('=').map((item) => item.trim())
        if (stem.length === 0 || wanted.length === 0 || extra.length > 0)
          return yield* notDone('Enter each part as a name, an equals sign and page numbers.')
        const pages = yield* Effect.fromResult(selection(wanted, main.pages, used))
        outputs.push({ name: stem + '.pdf', count: pages.length })
        partitions.push({ name: stem, pages })
      }
      if (new Set(partitions.map((item) => item.name.toLowerCase())).size !== parts.length)
        return yield* notDone('Use distinct output names.')
      sources.push({ id, revision, pages: parts.join(' · ') })
      filename = name + (mode === 'zip' ? '.zip' : '.pdf')
      pdfJob = { action: 'pdf.split', name, revision, partitions, output: mode === 'zip' ? 'zip' : 'pdf' }
    }
    const parsed = readAs(actions.download.input, { id, format: 'pdf', pdfJob })
    if (Result.isFailure(parsed)) return yield* notDone('Use a simple output name without a path or extension.')
    return { sources, outputs, filename, input: parsed.success }
  })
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
  const report = ({ message }: NotDone) => go({ state: 'error', message })
  const run = () => {
    if (step.state === 'ready') {
      const { review: chosen } = step
      go({ state: 'building', review: chosen })
      beginWith(
        asked(() => props.host.ask('download', chosen.input, result)),
        ({ url, pdfOutput }) => {
          go({ state: 'download', review: chosen, url, omitted: pdfOutput.reduce((n, r) => n + r.omitted, 0) })
        },
        report,
      )
    } else {
      go({ state: 'reading' })
      beginWith(review(props, form), (made) => go({ state: 'ready', review: made }), report)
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
            <button type="button" onClick={() => run()}>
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
