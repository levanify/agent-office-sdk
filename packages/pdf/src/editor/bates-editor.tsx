import { Result } from 'effect'
import { readAs } from '@office/core'
import type { FileHost } from '@office/core'
import { useState, type ReactNode } from 'react'
import type { PageEntry } from '../model/page-arrangement.ts'
import type { PdfDocument } from '../model/pdf-document.ts'
import { BatesInput, formatLabel } from '../model/bates.ts'
import { readPages } from './arrange-pages.tsx'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly place: string
  readonly revision: number
  readonly ready: boolean
}
function LabelPages({
  host,
  revision,
  ready,
  pages,
  close,
}: Props & { readonly pages: readonly PageEntry[]; readonly close: () => void }): ReactNode {
  const [prefix, setPrefix] = useState('DOC-')
  const [first, setFirst] = useState('1')
  const [digits, pad] = useState('6')
  const [chosen, select] = useState(() => new Set(pages.filter((p) => p.bates === undefined).map((p) => p.id)))
  const [offset, show] = useState(0)
  const [error, report] = useState<string>()
  const start = Number(first),
    padding = Number(digits)
  const input = readAs(BatesInput, { prefix, start, padding, pages: [...chosen] })
  const submit = () => {
    if (Result.isFailure(input)) return
    const reason = host.edit([{ edit: 'bates', ...input.success }], 'Assign Bates labels', revision)
    if (reason === undefined) close()
    else report(reason.refusal.message)
  }
  return (
    <section aria-label="PDF Bates numbering">
      <p>Choose pages in this file. Labels follow document order and stay with each page.</p>
      <form
        onSubmit={(e) => {
          e.preventDefault()
          submit()
        }}
      >
        <label>
          Bates prefix <input value={prefix} maxLength={24} onChange={(e) => setPrefix(e.currentTarget.value)} />
        </label>
        <label>
          First number{' '}
          <input
            type="number"
            required
            min={0}
            max={999990000}
            value={first}
            onChange={(e) => setFirst(e.currentTarget.value)}
          />
        </label>
        <label>
          Minimum digits{' '}
          <input type="number" required min={1} max={9} value={digits} onChange={(e) => pad(e.currentTarget.value)} />
        </label>
        <button type="button" onClick={() => select(new Set())}>
          Clear page selection
        </button>
        <button
          type="button"
          onClick={() => select(new Set(pages.filter((page) => page.bates === undefined).map((page) => page.id)))}
        >
          Choose unnumbered pages
        </button>
        <ol start={offset + 1}>
          {pages.slice(offset, offset + 24).map(({ id, page, bates }) => (
            <li key={id}>
              {bates === undefined ? (
                <label>
                  <input
                    type="checkbox"
                    checked={chosen.has(id)}
                    onChange={(e) => {
                      const next = new Set(chosen)
                      if (e.currentTarget.checked) next.add(id)
                      else next.delete(id)
                      select(next)
                    }}
                  />{' '}
                  Page {page}
                </label>
              ) : (
                <span>{bates}</span>
              )}
            </li>
          ))}
        </ol>
        {pages.length > 24 ? (
          <>
            <button type="button" disabled={offset === 0} onClick={() => show(offset - 24)}>
              Previous pages
            </button>
            <button type="button" disabled={offset + 24 >= pages.length} onClick={() => show(offset + 24)}>
              More pages
            </button>
          </>
        ) : null}
        {Result.isSuccess(input) ? (
          <>
            <p>
              {formatLabel(prefix, start, padding) + ' to ' + formatLabel(prefix, start + chosen.size - 1, padding)}
            </p>
            <p>{'Next start for another file · ' + (start + chosen.size)}</p>
          </>
        ) : (
          <p>
            Choose up to 1,000 unnumbered pages. Use letters, numbers, periods, underscores or hyphens for the prefix.
          </p>
        )}
        <button type="submit" disabled={!ready || Result.isFailure(input)}>
          Assign Bates labels
        </button>
        {error === undefined ? null : <span role="alert">{error}</span>}
      </form>
    </section>
  )
}
export function BatesEditor(props: Props): ReactNode {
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
        Bates numbering
      </button>
      {pages === undefined ? null : <LabelPages {...props} pages={pages} close={() => list(undefined)} />}
      {error === undefined ? null : <span role="alert">{error}</span>}
    </>
  )
}
