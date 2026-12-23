import type { ReactNode } from 'react'
import { Icon, usePart, useRead } from '@office/draw/editor'
import { tracksChanges } from '../model/unmarked-changes.ts'
import type { Open } from './panel-fields.tsx'

const says = 'Track Changes is on, but typing here is not marked'
function useUnmarked({ view }: Open): boolean {
  const canEdit = usePart(view.followers, 'state', () => view.canEdit),
    tracks = useRead(view.host, ({ reader }) => tracksChanges(reader))
  return canEdit && tracks
}
export function UnmarkedTyping({ view }: Open): ReactNode {
  return useUnmarked({ view }) ? (
    <button
      type="button"
      className="ao-status-word ao-doc-unmarked"
      data-kind="warn"
      aria-label={says}
      onClick={() => {
        if (view.panel !== 'changes') view.openPanel('changes')
      }}
    >
      <Icon name="warning" />
      <span>{says}</span>
    </button>
  ) : null
}
export function UnmarkedAdvice({ view }: Open): ReactNode {
  return useUnmarked({ view }) ? (
    <div className="ao-panel-part">
      <p>
        Track Changes is on in this file, but typing here is saved without marks. To mark a change for a reviewer, use
        Suggest a change
      </p>
    </div>
  ) : null
}
