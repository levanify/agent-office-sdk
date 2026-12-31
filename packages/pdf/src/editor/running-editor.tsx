import { Result } from 'effect'
import { readAs } from '@office/core'
import type { FileHost } from '@office/core'
import { useState, type ReactNode } from 'react'
import type { PdfDocument } from '../model/pdf-document.ts'
import type { PageEntry } from '../model/page-arrangement.ts'
import { runningText, validateTemplate, Furniture } from '../model/page-furniture.ts'
import { readPages } from './arrange-pages.tsx'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly revision: number
  readonly ready: boolean
  readonly place: string
}
function Form({
  host,
  revision,
  ready,
  pages,
  close,
}: { readonly pages: readonly PageEntry[]; readonly close: () => void } & Props): ReactNode {
  const applied = pages.find((p) => p.running !== undefined)?.running?.template
  const [header, setHeader] = useState(applied?.header ?? '')
  const [footer, setFooter] = useState(applied?.footer ?? 'Page {page} of {pages}')
  const [start, setStart] = useState(String(applied?.number.start ?? 1))
  const [padding, setPadding] = useState(String(applied?.number.padding ?? 1))
  const [all, setAll] = useState(applied?.all ?? true)
  const [chosen, select] = useState(() => new Set(pages.filter((p) => p.running !== undefined).map((p) => p.id)))
  const [error, report] = useState<string>()
  const [offset, show] = useState(0)
  const number = { start: Number(start), padding: Number(padding) }
  const submit = (clear: boolean) => {
    const input = readAs(
      Furniture,
      clear
        ? { pages: 'all', header: '', footer: '', number: { start: 1, padding: 1 } }
        : { pages: all ? 'all' : [...chosen], header, footer, number },
    )
    if (Result.isFailure(input)) {
      report('Choose up to 1,000 pages and printable ASCII text with valid numbering.')
      return
    }
    const issue = validateTemplate(
      input.success,
      pages.map((page) => page.id),
    )
    if (issue !== undefined) {
      report(issue.message)
      return
    }
    const problem = host.edit(
      [{ edit: 'pageFurniture', ...input.success }],
      clear ? 'Remove running text' : 'Update headers and footers',
      revision,
    )
    if (problem === undefined) close()
    else report(problem.refusal.message)
  }
  return (
    <section aria-label="Running PDF text">
      <p>
        Use {'{page}'} for the page number and {'{pages}'} for the total. The preview follows the current page order.
      </p>
      <form
        onSubmit={(event) => {
          event.preventDefault()
          submit(false)
        }}
      >
        <label>
          Header template <input value={header} maxLength={120} onChange={(e) => setHeader(e.currentTarget.value)} />
        </label>
        <label>
          Footer template <input value={footer} maxLength={120} onChange={(e) => setFooter(e.currentTarget.value)} />
        </label>
        <label>
          Starting number{' '}
          <input
            type="number"
            required
            min={0}
            max={999990000}
            value={start}
            onChange={(e) => setStart(e.currentTarget.value)}
          />
        </label>
        <label>
          Minimum digits{' '}
          <input
            type="number"
            required
            min={1}
            max={9}
            value={padding}
            onChange={(e) => setPadding(e.currentTarget.value)}
          />
        </label>
        <label>
          <input type="checkbox" checked={all} onChange={(e) => setAll(e.currentTarget.checked)} /> All pages including
          new pages
        </label>
        <ol start={offset + 1} aria-label="Running text preview">
          {pages.slice(offset, offset + 12).map(({ id, page }) => {
            const preview = runningText(
              { header, footer, number: { ...number, padding: Math.min(9, Math.max(1, number.padding)) } },
              page - 1,
              pages.length,
            )
            const active = all || chosen.has(id)
            return (
              <li key={id}>
                {all ? null : (
                  <label>
                    <input
                      type="checkbox"
                      checked={active}
                      onChange={(event) => {
                        const next = new Set(chosen)
                        if (event.currentTarget.checked) next.add(id)
                        else next.delete(id)
                        select(next)
                      }}
                    />{' '}
                    Page {page}
                  </label>
                )}
                {active ? (
                  <>
                    <span>{preview.header}</span> <span>{preview.footer}</span>
                  </>
                ) : null}
              </li>
            )
          })}
        </ol>
        {pages.length > 12 ? (
          <>
            <button type="button" disabled={offset === 0} onClick={() => show(offset - 12)}>
              Previous previews
            </button>
            <button type="button" disabled={offset + 12 >= pages.length} onClick={() => show(offset + 12)}>
              More previews
            </button>
          </>
        ) : null}
        <button type="submit" disabled={!ready || (header === '' && footer === '')}>
          Apply running text
        </button>
        {applied === undefined ? null : (
          <button type="button" disabled={!ready} onClick={() => submit(true)}>
            Remove running text
          </button>
        )}
        {error === undefined ? null : <span role="alert">{error}</span>}
      </form>
    </section>
  )
}
export function RunningEditor(props: Props): ReactNode {
  const [pages, list] = useState<readonly PageEntry[]>()
  const [busy, load] = useState(false)
  const [error, report] = useState<string>()
  const toggle = async () => {
    if (pages !== undefined) {
      list(undefined)
      return
    }
    load(true)
    report(undefined)
    try {
      list(await readPages(props))
    } catch (reason) {
      report(reason instanceof Error ? reason.message : 'Cannot read these pages.')
    } finally {
      load(false)
    }
  }
  return (
    <>
      <button
        type="button"
        aria-expanded={pages !== undefined}
        disabled={!props.ready || busy}
        onClick={() => {
          void toggle()
        }}
      >
        Headers and footers
      </button>
      {pages === undefined ? null : <Form {...props} pages={pages} close={() => list(undefined)} />}
      {error === undefined ? null : <span role="alert">{error}</span>}
    </>
  )
}
