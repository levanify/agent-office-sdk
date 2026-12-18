import type { ReactNode } from 'react'
import type { Entry } from '../connection/library.ts'
import type { Moments } from '../hooks/moment.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'

export function LastChanged({ entry: { id, at, by, review }, moments }: { readonly entry: Entry; readonly moments: Moments }): ReactNode {
  const office = useOffice()
  return <>
    {review === undefined ? null : <button type="button" className="ao-waits" onClick={() => { office.show({ at: 'review', file: id, draft: review }) }}>Needs a decision</button>}
    <span className="ao-lately">{at === undefined ? null : <><time dateTime={at}>{moments.ago(at)}</time>{by === undefined ? null : <span title={by}>{by}</span>}</>}</span>
  </>
}
export function NewestFirst(): ReactNode {
  const { library } = useConnection(), order = useStore(library.order), isNewest = order === 'newest'
  return <button type="button" className="ao-newest" aria-pressed={isNewest} title="Newest first" onClick={() => { library.order.put(isNewest ? 'name' : 'newest') }}>Last changed</button>
}
