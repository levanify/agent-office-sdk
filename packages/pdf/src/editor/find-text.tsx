import { MarkText } from './mark-text.tsx'
import { isRefusal, type FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import { asked, beginWith } from '@office/draw/editor/effect'
import { useState, type ReactNode } from 'react'
import { Schema } from 'effect'
import type { PdfDocument } from '../model/pdf-document.ts'
import { pdfSearch } from '../model/search-request.ts'

const hit = Schema.Struct({
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  width: Schema.Finite.check(Schema.isGreaterThan(0)),
  height: Schema.Finite.check(Schema.isGreaterThan(0)),
  match: Schema.Struct({
    text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256)),
    quads: Schema.Array(Schema.Array(Schema.Finite).check(Schema.isBetweenLength(8, 8))).check(
      Schema.isMinLength(1),
      Schema.isMaxLength(256),
    ),
  }),
})
const found = Schema.Struct({
  revision: Schema.Natural,
  objects: Schema.Array(Schema.Struct({ pdf: hit })),
  next: Schema.optional(Schema.String),
})
type Hit = typeof hit.Type
export type Highlight = Hit & { readonly revision: number }
interface Results {
  readonly hits: readonly Hit[]
  readonly selected: number
  readonly more: string | undefined
}
export function HighlightText({ result }: { readonly result: Highlight }): ReactNode {
  return (
    <svg role="img" aria-label="Search match" viewBox={'0 0 ' + result.width + ' ' + result.height}>
      {result.match.quads.map((q, index) => (
        <polygon
          key={index}
          points={[0, 2, 4, 6].map((i) => q[i] + ',' + q[i + 1]).join(' ')}
          fill="#ffbb00"
          fillOpacity={0.45}
          stroke="#ad6000"
          strokeWidth="1"
          vectorEffect="non-scaling-stroke"
        />
      ))}
    </svg>
  )
}
export function FindText({
  host,
  revision,
  count,
  select,
}: {
  readonly host: FileHost<PdfDocument>
  readonly revision: number
  readonly count: number
  readonly select: (result: Highlight | undefined) => void
}): ReactNode {
  const [query, change] = useState('')
  const [sensitive, exact] = useState(false)
  const [first, start] = useState('1'),
    [last, end] = useState(String(count))
  const [results, show] = useState<Results>()
  const [waiting, busy] = useState(false)
  const [error, report] = useState<string>()
  const ready = useRead(host, (v) => v.connected && v.waiting === 0 && v.revision === revision)
  const clear = () => {
    select(undefined)
    report(undefined)
    show(undefined)
  }
  const choose = (next: Results) => {
    const hit = next.hits[next.selected]
    select(hit === undefined ? undefined : { ...hit, revision })
    show(next)
  }
  const find = (prior?: Results) => {
    if (prior === undefined) clear()
    const request = pdfSearch({
      query,
      pageRange: { first: Number(first), last: Number(last) },
      options: { caseSensitive: sensitive },
    })
    if (isRefusal(request)) {
      report(request.message)
      return
    }
    busy(true)
    const wish = { id: host.view().id, ...request, ...(prior?.more === undefined ? {} : { after: prior.more }) }
    beginWith(
      asked(() => host.ask('fetch', wish, found)),
      (page) => {
        busy(false)
        if (host.view().revision !== revision) return
        if (page.revision !== revision) {
          report('This document has changed. Search again.')
          return
        }
        const known = prior?.hits ?? []
        choose({ hits: [...known, ...page.objects.map((o) => o.pdf)], selected: known.length, more: page.next })
        report(undefined)
      },
      ({ message }) => {
        report(message)
        busy(false)
      },
    )
  }
  return (
    <form
      role="search"
      aria-label="PDF text"
      onSubmit={(event) => {
        event.preventDefault()
        if (ready && !waiting) find()
      }}
    >
      <input
        type="search"
        required
        maxLength={256}
        aria-label="Find in PDF"
        placeholder="Find in PDF"
        value={query}
        disabled={!ready || waiting}
        onChange={(e) => {
          clear()
          change(e.currentTarget.value)
        }}
      />
      <button type="submit" disabled={!ready || waiting || query === ''}>
        Find
      </button>
      <details>
        <summary>Search options</summary>
        <label>
          <input
            type="checkbox"
            checked={sensitive}
            disabled={waiting}
            onChange={(e) => {
              clear()
              exact(e.currentTarget.checked)
            }}
          />{' '}
          Match case
        </label>
        <label>
          From page{' '}
          <input
            type="number"
            min={1}
            max={count}
            required
            value={first}
            disabled={waiting}
            onChange={(e) => {
              clear()
              start(e.currentTarget.value)
            }}
          />
        </label>
        <label>
          Through page{' '}
          <input
            type="number"
            min={1}
            max={count}
            required
            value={last}
            disabled={waiting}
            onChange={(e) => {
              clear()
              end(e.currentTarget.value)
            }}
          />
        </label>
      </details>
      {results === undefined ? null : results.hits.length === 0 ? (
        <span role="status">No matches</span>
      ) : (
        <>
          <span role="status">
            {results.selected + 1} of {results.hits.length}
            {results.more === undefined ? '' : '+'} matches
          </span>
          <button
            type="button"
            disabled={!ready || waiting || results.selected === 0}
            onClick={() => choose({ ...results, selected: results.selected - 1 })}
          >
            Previous match
          </button>
          <button
            type="button"
            disabled={!ready || waiting || (results.selected + 1 === results.hits.length && results.more === undefined)}
            onClick={() => {
              if (results.selected + 1 < results.hits.length) choose({ ...results, selected: results.selected + 1 })
              else find(results)
            }}
          >
            Next match
          </button>
          <MarkText
            host={host}
            revision={revision}
            selection={results.hits[results.selected]}
            disabled={!ready || waiting}
          />
        </>
      )}
      {error === undefined ? null : <span role="alert">{error}</span>}
    </form>
  )
}
