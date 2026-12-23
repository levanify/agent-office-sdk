import { useState, type ReactNode } from 'react'
import { IconPress, Panel, Press } from '@office/draw/editor'
import type { Failure } from '../connection/failure.ts'
import { Papers } from '../connection/papers.ts'
import { Loads, Wrong } from '../controls/loads.tsx'
import { useConnection } from '../hooks/use-office.ts'

interface Version {
  readonly kind: 'document' | 'deck'
  readonly id: string
  readonly revision: number
  readonly onBack: () => void
  readonly onClose: () => void
  readonly onRestore: () => void
  readonly busy: boolean
  readonly failure: Failure | undefined
}
export function OutlineVersion({ kind, id, revision, onBack, onClose, onRestore, busy, failure }: Version): ReactNode {
  const [cursors, setCursors] = useState<readonly string[]>([])
  const { papers } = useConnection()
  const source = Papers.savedOf(papers).outlines.of(`${id} ${revision} ${cursors.at(-1) ?? ''}`)
  return (
    <Panel title={`${kind === 'deck' ? 'Deck' : 'Document'} version ${revision}`} onClose={onClose}>
      <div className="ao-panel-part ao-compare-head">
        <IconPress says="Back to the history" icon="left" onPress={onBack} />
        <span>{kind === 'deck' ? 'Saved slide order' : 'Saved document outline'}</span>
      </div>
      <Wrong failure={failure} />
      {cursors.length === 0 ? null : (
        <div className="ao-panel-part">
          <Press
            says="Previous entries"
            onPress={() => {
              setCursors(cursors.slice(0, -1))
            }}
          />
        </div>
      )}
      <Loads from={source} says="Getting the saved outline">
        {({ entries, next }) => (
          <div className="ao-panel-part">
            {entries.length === 0 ? (
              <p>No outline entries in this version.</p>
            ) : (
              <dl>
                {entries.map(({ place, title, id: identity }) => (
                  <div key={identity ?? place}>
                    <dt>{place}</dt>
                    <dd>{title}</dd>
                  </div>
                ))}
              </dl>
            )}
            {next === undefined ? null : (
              <Press
                says="Next entries"
                onPress={() => {
                  setCursors([...cursors, next])
                }}
              />
            )}
            <Press says="Restore this version" look="main" onPress={onRestore} off={busy} />
          </div>
        )}
      </Loads>
    </Panel>
  )
}
