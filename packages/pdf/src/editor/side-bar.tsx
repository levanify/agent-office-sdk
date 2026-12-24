import { usePart } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import type { Desk } from './desk.ts'
import { PageStrip } from './page-strip.tsx'

function Outline({ desk }: { readonly desk: Desk }): ReactNode {
  const { reads, view } = desk
  const { value, error } = usePart(reads.bookmarks, 'bookmarks', () => reads.bookmarks.read('bookmarks'))
  if (value === undefined) return <p role="status">{error ?? 'Loading bookmarks…'}</p>
  if (value.length === 0) return <p>This PDF has no bookmarks.</p>
  return (
    <ol className="pdf-outline">
      {value.map(({ title, depth, page }, i) => (
        <li key={`${i} ${title}`} style={{ paddingInlineStart: depth * 14 }}>
          <button type="button" onClick={() => view.goTo(page)}>
            <span>{title}</span>
            <span>{page}</span>
          </button>
        </li>
      ))}
    </ol>
  )
}

export function SideBar({ desk, page }: { readonly desk: Desk; readonly page: number }): ReactNode {
  const [tab, show] = useState<'pages' | 'outline'>('pages')
  return (
    <aside className="pdf-side" aria-label="Pages and outline">
      <div role="tablist" aria-label="Sidebar">
        <button type="button" role="tab" aria-selected={tab === 'pages'} onClick={() => show('pages')}>
          Pages
        </button>
        <button type="button" role="tab" aria-selected={tab === 'outline'} onClick={() => show('outline')}>
          Outline
        </button>
      </div>
      {tab === 'pages' ? <PageStrip desk={desk} page={page} /> : <Outline desk={desk} />}
    </aside>
  )
}
