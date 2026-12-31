import { Effect } from 'effect'
import { useState, type ReactNode } from 'react'
import { Press, Question } from '@office/draw/editor'
import type { Entry } from '../connection/library.ts'
import { KindIcon } from '../controls/kind-icon.tsx'
import { Loads, Wrong } from '../controls/loads.tsx'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useTitle } from '../hooks/use-title.ts'
import { useWork } from '../hooks/use-work.ts'

export function CompareDocuments({ id, onLeave }: { readonly id: string; readonly onLeave: () => void }): ReactNode {
  const { library, finished } = useConnection(),
    office = useOffice(),
    { title } = useTitle(id),
    work = useWork(),
    [path, setPath] = useState<readonly Entry[]>([]),
    here = path.at(-1)
  const choose = (entry: Entry) => (): void => {
    if (entry.kind !== 'document') {
      setPath([...path, entry])
      return
    }
    const areSaved = Effect.all([finished(id), finished(entry.id)], { concurrency: 'unbounded' })
    work.run(
      Effect.map(
        Effect.andThen(areSaved, library.compared(id, entry, `${title} compared with ${entry.title}`)),
        (made) => {
          onLeave()
          if (made !== undefined) office.open(made)
        },
      ),
    )
  }
  const row = (entry: Entry): ReactNode => (
    <button key={entry.id} type="button" className="ao-item" disabled={work.busy} onClick={choose(entry)}>
      <KindIcon kind={entry.kind} />
      {entry.title}
    </button>
  )
  return (
    <Question
      title={`Compare "${title}" with`}
      onLeave={onLeave}
      buttons={<Press says="Cancel" look="plain" onPress={onLeave} />}
    >
      <p className="ao-hint">
        This makes a new document. It shows what the document you choose has added, removed or changed, as tracked
        changes.
      </p>
      <nav className="ao-crumbs" aria-label="Where to look">
        <button type="button" onClick={() => setPath([])}>
          All workspaces
        </button>
        {path.map((entry, at) => (
          <button key={entry.id} type="button" onClick={() => setPath(path.slice(0, at + 1))}>
            {entry.title}
          </button>
        ))}
      </nav>
      <div className="ao-choosing">
        {here === undefined ? (
          <Loads from={library.workspaces} says="Getting the workspaces">
            {(spaces) => spaces.map(row)}
          </Loads>
        ) : (
          <Loads key={here.id} from={library.inside.of(here.id)} says="Getting the documents">
            {({ entries }) => {
              const shown = entries.filter((e) => e.kind === 'folder' || (e.kind === 'document' && e.id !== id))
              return shown.length === 0 ? <p className="ao-empty">No other documents in here</p> : shown.map(row)
            }}
          </Loads>
        )}
      </div>
      <Wrong failure={work.failure} />
    </Question>
  )
}
