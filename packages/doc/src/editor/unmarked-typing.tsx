import type { ReactNode } from 'react'
import { Icon, usePart, useRead } from '@office/draw/editor'
import { tracksChanges } from '../model/unmarked-changes.ts'
import type { Open } from './panel-fields.tsx'

function useUnmarked({ view }: Open): boolean {
  const canEdit = usePart(view.followers, 'state', () => view.canEdit),
    tracks = useRead(view.host, ({ reader }) => tracksChanges(reader))
  return canEdit && tracks
}
export function UnmarkedTyping({ view }: Open): ReactNode {
  return useUnmarked({ view }) ? (
    <button
      type="button"
      className="ao-status-word"
      data-kind="warn"
      onClick={() => {
        if (view.panel !== 'changes') view.openPanel('changes')
      }}
    >
      <Icon name="warning" />
      Track Changes is on, but typing here is not marked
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
