import { useState, type ReactNode } from 'react'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import type { FileHost } from '@office/core'
import { useRead } from '@office/draw/editor'
import type { PdfDocument } from '../model/pdf-document.ts'
import { Bookmarks as Entries, type Bookmark } from '../model/outline.ts'

interface Props {
  readonly host: FileHost<PdfDocument>
  readonly count: number
  readonly revision: number
  readonly turn: (page: number) => void
}
const result = Schema.Struct({
  revision: Schema.Int,
  next: Schema.optional(Schema.String),
  objects: Schema.Array(
    Schema.Struct({
      pdf: Schema.Struct({
        page: Schema.Int.check(Schema.isGreaterThan(0)),
        bookmark: Schema.Struct({ title: Schema.String, depth: Schema.Int }),
      }),
    }),
  ),
})
async function entriesFor({ host, revision }: Props) {
  let after: string | undefined
  const entries: Bookmark[] = []
  do {
    const page = await host.ask(
      'fetch',
      { id: host.view().id, what: 'object', place: 'pdf.bookmarks', ...(after === undefined ? {} : { after }) },
      result,
    )
    if (page.revision !== revision) throw Error('This PDF has changed. Open bookmarks again.')
    for (const { pdf } of page.objects) entries.push({ ...pdf.bookmark, page: pdf.page })
    after = page.next
    if (after !== undefined && (page.objects.length === 0 || entries.length >= 512))
      throw Error('Cannot read all bookmarks.')
  } while (after !== undefined)
  return Schema.decodeUnknownSync(Entries)(entries)
}
function endOf(items: readonly Bookmark[], index: number) {
  const level = items[index]?.depth ?? 0
  let end = index + 1
  while ((items[end]?.depth ?? -1) > level) end++
  return end
}
function Row({
  item,
  index,
  items,
  change,
  count,
}: {
  readonly item: Bookmark
  readonly index: number
  readonly count: number
  readonly items: readonly Bookmark[]
  readonly change: (items: readonly Bookmark[]) => void
}): ReactNode {
  const end = endOf(items, index)
  const group = items.slice(index, end)
  const depth = item.depth
  let before = index - 1
  while ((items[before]?.depth ?? -1) > depth) before--
  const previous = items[before]?.depth === depth
  const next = items[end]?.depth === depth
  const replace = (first: number, last: number, insert: readonly Bookmark[]) =>
    change([...items.slice(0, first), ...insert, ...items.slice(last)])
  const shift = (by: 1 | -1) => {
    let insert = end
    if (by === -1) while ((items[insert]?.depth ?? -1) >= depth) insert++
    replace(index, insert, [
      ...items.slice(end, insert),
      ...group.map((entry) => ({ ...entry, depth: entry.depth + by })),
    ])
  }
  const name = 'bookmark ' + (index + 1)
  return (
    <li style={{ paddingInlineStart: depth * 12 }}>
      <input
        type="text"
        required
        maxLength={200}
        aria-label={'Bookmark ' + (index + 1) + ' title'}
        value={item.title}
        onChange={(event) => replace(index, index + 1, [{ ...item, title: event.currentTarget.value }])}
      />
      <label>
        Page{' '}
        <input
          type="number"
          min={1}
          max={count}
          required
          aria-label={'Bookmark ' + (index + 1) + ' page'}
          value={item.page === 0 ? '' : item.page}
          onChange={(event) => replace(index, index + 1, [{ ...item, page: Number(event.currentTarget.value) }])}
        />
      </label>
      <button
        type="button"
        aria-label={'Move ' + name + ' up'}
        disabled={!previous}
        onClick={() => replace(before, end, [...group, ...items.slice(before, index)])}
      >
        ↑
      </button>
      <button
        type="button"
        aria-label={'Move ' + name + ' down'}
        disabled={!next}
        onClick={() => replace(index, endOf(items, end), [...items.slice(end, endOf(items, end)), ...group])}
      >
        ↓
      </button>
      <button
        type="button"
        aria-label={'Indent ' + name}
        disabled={!previous || group.some((entry) => entry.depth === 15)}
        onClick={() => shift(1)}
      >
        Indent
      </button>
      <button type="button" aria-label={'Outdent ' + name} disabled={depth === 0} onClick={() => shift(-1)}>
        Outdent
      </button>
      <button type="button" aria-label={'Remove ' + name} onClick={() => replace(index, end, [])}>
        {group.length > 1 ? 'Remove section' : 'Remove'}
      </button>
    </li>
  )
}
function Panel(props: Props): ReactNode {
  const { host, revision, turn, count } = props
  const [entries, show] = useState<readonly Bookmark[]>()
  const [items, change] = useState<readonly Bookmark[]>()
  const [error, setError] = useState<string>()
  const [load] = useState(() => () => {
    let current = true
    const report = (reason: unknown): void => {
      if (current) setError(reason instanceof Error ? reason.message : 'Cannot read bookmarks.')
    }
    void entriesFor(props).then((data) => {
      if (current) show(data)
    }, report)
    return () => {
      current = false
    }
  })
  const { ready, role } = useRead(host, (v) => ({
    ready: v.connected && v.waiting === 0 && v.revision === revision,
    role: v.role,
  }))
  const edit = (role === 'owner' || role === 'editor') && host.canDo?.('setBookmarks')
  return (
    <section className="pdf-bookmarks" aria-label="PDF bookmarks" ref={load}>
      {error === undefined ? null : <span role="alert">{error}</span>}
      {entries === undefined ? (
        error === undefined ? (
          <span role="status">Loading bookmarks…</span>
        ) : null
      ) : !edit || items === undefined ? (
        <>
          {entries.length === 0 ? (
            <span>No bookmarks</span>
          ) : (
            <ol>
              {entries.map(({ title, page, depth }, i) => (
                <li key={i} style={{ paddingInlineStart: depth * 12 }}>
                  <button type="button" aria-label={title + ', page ' + page} onClick={() => turn(page)}>
                    {title} · {page}
                  </button>
                </li>
              ))}
            </ol>
          )}
          {edit ? (
            <button type="button" disabled={!ready} onClick={() => change(entries)}>
              Edit bookmarks
            </button>
          ) : null}
        </>
      ) : (
        <form
          aria-label="Edit PDF bookmarks"
          onSubmit={(event) => {
            event.preventDefault()
            if (Result.isFailure(readAs(Entries, items))) {
              setError('Enter a title and a valid destination for every bookmark.')
              return
            }
            const problem = host.edit(
              [{ edit: 'setBookmarks', entries: items, revision }],
              'Edit PDF bookmarks',
              revision,
            )
            setError(problem?.refusal.message)
            if (problem === undefined) change(undefined)
          }}
        >
          <ol>
            {items.map((item, i) => (
              <Row key={i} item={item} index={i} items={items} count={count} change={change} />
            ))}
          </ol>
          <button
            type="button"
            disabled={items.length >= 512}
            onClick={() => change([...items, { title: '', page: 1, depth: 0 }])}
          >
            Add bookmark
          </button>
          <button type="submit" disabled={!ready}>
            Save bookmarks
          </button>
          <button
            type="button"
            onClick={() => {
              setError(undefined)
              change(undefined)
            }}
          >
            Cancel
          </button>
        </form>
      )}
    </section>
  )
}
export function Bookmarks(props: Props): ReactNode {
  const [open, toggle] = useState(false)
  return (
    <>
      <button type="button" aria-expanded={open} onClick={() => toggle(!open)}>
        Bookmarks
      </button>
      {open ? <Panel key={props.revision} {...props} /> : null}
    </>
  )
}
