import { Effect } from 'effect'
import { useState, type ReactNode } from 'react'
import { Press, Question } from '@office/draw/editor'
import type { Entry } from '../connection/library.ts'
import { KindIcon } from '../controls/kind-icon.tsx'
import { Loads, Wrong } from '../controls/loads.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import { useMoving } from './use-files.ts'

export function MoveTo({
  entries,
  initialPath,
  onLeave,
}: {
  readonly entries: readonly Entry[]
  readonly initialPath: readonly Entry[]
  readonly onLeave: () => void
}): ReactNode {
  const { library } = useConnection(),
    [path, setPath] = useState<readonly Entry[]>(initialPath),
    work = useWork(),
    move = useMoving()
  const here = path.at(-1),
    [space] = path,
    [from] = initialPath
  const go = (): void => {
    if (here !== undefined && space !== undefined)
      work.run(Effect.map(move(entries, here, from?.id ?? '', space.id), onLeave))
  }
  const row = (entry: Entry, onward: readonly Entry[]): ReactNode => (
    <button
      key={entry.id}
      type="button"
      className="ao-item"
      onClick={() => {
        setPath(onward)
      }}
    >
      <KindIcon kind={entry.kind} />
      {entry.title}
    </button>
  )
  return (
    <Question
      title={entries.length === 1 ? `Move "${entries[0]?.title ?? ''}"` : `Move ${entries.length} items`}
      onLeave={onLeave}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={onLeave} />
          <Press
            says={here === undefined ? 'Move here' : `Move to "${here.title}"`}
            look="main"
            off={here === undefined || here.id === initialPath.at(-1)?.id || work.busy}
            onPress={go}
          />
        </>
      }
    >
      <nav className="ao-crumbs" aria-label="Where it goes">
        <button
          type="button"
          onClick={() => {
            setPath([])
          }}
        >
          All workspaces
        </button>
        {path.map((entry, at) => (
          <button
            key={entry.id}
            type="button"
            onClick={() => {
              setPath(path.slice(0, at + 1))
            }}
          >
            {entry.title}
          </button>
        ))}
      </nav>
      <div className="ao-choosing">
        {here === undefined ? (
          <Loads from={library.workspaces} says="Getting the workspaces">
            {(spaces) => spaces.map((entry) => row(entry, [entry]))}
          </Loads>
        ) : (
          <Loads key={here.id} from={library.inside.of(here.id)} says="Getting the folders">
            {({ entries: inside }) => {
              const folders = inside.filter(
                (entry) => entry.kind === 'folder' && !entries.some((e) => e.id === entry.id),
              )
              return folders.length === 0 ? (
                <p className="ao-empty">No folders in here</p>
              ) : (
                folders.map((entry) => row(entry, [...path, entry]))
              )
            }}
          </Loads>
        )}
      </div>
      {space !== undefined && space.id !== from?.id ? (
        <p className="ao-hint">
          This is another workspace. Everyone who can open it will be able to open what you move
        </p>
      ) : null}
      <Wrong failure={work.failure} />
    </Question>
  )
}
