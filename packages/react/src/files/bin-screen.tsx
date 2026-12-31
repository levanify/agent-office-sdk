import { Effect } from 'effect'
import type { ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import { isFile } from '../connection/library.ts'
import { KindIcon } from '../controls/kind-icon.tsx'
import { kindNames } from '../controls/kind-names.ts'
import { Loads, Nothing, Wrong } from '../controls/loads.tsx'
import { kindInWords, PreviewTag } from '../controls/preview.tsx'
import { Rows } from '../controls/rows.tsx'
import { useMoments } from '../hooks/moment.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { useWork } from '../hooks/use-work.ts'
import { inOrder } from './in-order.ts'
import { LastChanged, NewestFirst } from './last-changed.tsx'

export function BinScreen(): ReactNode {
  const { library, follow, say } = useConnection(),
    work = useWork()
  const back = (id: string, title: string): void => {
    work.run(
      Effect.map(library.bringBack(id), (outcome) => {
        follow(outcome, () => {
          say(`"${title}" is back`)
        })
      }),
    )
  }
  return (
    <section className="ao-files" aria-label="Bin">
      <header className="ao-files-head">
        <h1 className="ao-crumbs">
          <span>Bin</span>
        </h1>
      </header>
      <p className="ao-hint">What is here stays for 30 days, and is then gone for good</p>
      <Wrong failure={work.failure} />
      <Loads from={library.bin} says="Getting the bin" lines={6}>
        {({ entries, more }) =>
          entries.length === 0 ? (
            <Nothing title="The bin is empty" />
          ) : (
            <>
              <Rows of={entries}>
                {(entry) => (
                  <li key={entry.id} className="ao-entry">
                    <span className="ao-row-name">
                      <KindIcon kind={entry.kind} />
                      <span>{entry.title}</span>
                      <PreviewTag kind={entry.kind} />
                    </span>
                    <span className="ao-row-kind">{kindNames[entry.kind]}</span>
                    <Press
                      says="Bring back"
                      look="plain"
                      off={work.busy}
                      onPress={() => {
                        back(entry.id, entry.title)
                      }}
                    />
                  </li>
                )}
              </Rows>
              {more ? <p className="ao-hint">Only the newest {entries.length} are shown</p> : null}
            </>
          )
        }
      </Loads>
    </section>
  )
}
export function SharedScreen(): ReactNode {
  const { library } = useConnection(),
    office = useOffice(),
    moments = useMoments(),
    order = useStore(library.order)
  return (
    <section className="ao-files" aria-label="Shared with me">
      <header className="ao-files-head">
        <h1 className="ao-crumbs">
          <span>Shared with me</span>
        </h1>
      </header>
      <Loads from={library.shared} says="Getting what is shared with you" lines={6}>
        {({ entries, more }) =>
          entries.length === 0 ? (
            <Nothing title="Nothing here yet">
              <p>Files that somebody shares with you alone appear here</p>
            </Nothing>
          ) : (
            <>
              <div className="ao-chosen">
                <span>{entries.length === 1 ? '1 item' : `${entries.length} items`}</span>
                <NewestFirst />
              </div>
              <Rows of={inOrder(entries, order)}>
                {(entry) => (
                  <li key={entry.id} className="ao-entry">
                    <button
                      type="button"
                      className="ao-row-name"
                      aria-description={kindInWords(entry.kind)}
                      onClick={() => {
                        if (isFile(entry.kind)) office.open(entry.id)
                        else office.show({ at: 'files', folder: entry.id })
                      }}
                    >
                      <KindIcon kind={entry.kind} />
                      <span>{entry.title}</span>
                      <PreviewTag kind={entry.kind} unheard />
                    </button>
                    <LastChanged entry={entry} moments={moments} />
                  </li>
                )}
              </Rows>
              {more ? (
                <p className="ao-hint">Only the first {entries.length} by name are shown. Search finds the rest</p>
              ) : null}
            </>
          )
        }
      </Loads>
    </section>
  )
}
