import { Effect } from 'effect'
import type { DelimitedInput } from '@office/core'
import { lazy, Suspense, useState, type DragEvent, type KeyboardEvent, type ReactNode } from 'react'
import { Press, type MenuItem } from '@office/draw/editor'
import { isFile, kindOfName, type Entry } from '../connection/library.ts'
import { AskPassword } from '../controls/ask-password.tsx'
import { AskName } from '../controls/ask-name.tsx'
import { Loads, Nothing, Wrong } from '../controls/loads.tsx'
import { MoveTo } from './move-to.tsx'
import { Rows } from '../controls/rows.tsx'
import { carriesItems, carryItems, itemsCarried } from '../hooks/carrying.ts'
import { moveToRow, takesFiles } from '../hooks/page.ts'
import { useConnection, useMe, useOffice } from '../hooks/use-office.ts'
import { useMoments } from '../hooks/moment.ts'
import { useStore } from '../hooks/use-store.ts'
import { useWork } from '../hooks/use-work.ts'
import { laterQuestion } from '../controls/later-question.tsx'
import { Soon } from '../controls/soon.tsx'
import { EntryRow } from './entry-row.tsx'
import { inOrder } from './in-order.ts'
import { NewestFirst } from './last-changed.tsx'
import { NewMenu } from './new-menu.tsx'
import { useMoving, useUploads } from './use-files.ts'

const Sharing = lazy(() => laterQuestion(() => import('./other-questions.ts').then((its) => its.Sharing)))

type Asking =
  | { readonly kind: 'rename'; readonly entry: Entry }
  | { readonly kind: 'share' }
  | { readonly kind: 'move'; readonly entries: readonly Entry[] }

export function FolderInside({ path }: { readonly path: readonly Entry[] }): ReactNode {
  const { library, prepare, follow, say, sayMoved, finished } = useConnection(),
    office = useOffice(),
    me = useMe(),
    [space] = path,
    here = path.at(-1),
    fixed = me?.onlyReads === true
  const [chosen, setChosen] = useState<ReadonlySet<string>>(new Set()),
    [asking, setAsking] = useState<Asking | undefined>(undefined),
    [over, setOver] = useState(false)
  const moments = useMoments(),
    order = useStore(library.order),
    work = useWork(),
    move = useMoving(),
    uploads = useUploads((id, draft) => {
      if (draft === undefined) office.open(id)
      else office.show({ at: 'review', file: id, draft })
    })
  const creation = useStore(library.creation),
    [locked] = uploads.locked
  if (space === undefined || here === undefined) return null
  const take = (files: readonly File[], settings?: DelimitedInput): void => {
    const good = files.filter(
      (file) => kindOfName(file.name, creation.state === 'ready' ? creation.value : []) !== undefined,
    )
    if (good.length < files.length)
      say(
        `${files.length - good.length} of ${files.length} files are not supported in this workspace, so they were left out`,
      )
    if (good.length > 0) uploads.send(good, here.id, settings)
  }
  const open = (entry: Entry): void => {
    if (isFile(entry.kind)) office.open(entry.id)
    else office.show({ at: 'files', folder: entry.id })
  }
  const leave = (): void => {
    setAsking(undefined)
  }
  const bin = (entries: readonly Entry[]): void => {
    const removed = Effect.forEach(entries, (entry) => Effect.andThen(finished(entry.id), library.remove(entry)))
    work.run(
      Effect.map(removed, (outcomes) => {
        follow(outcomes, (changes) => {
          for (const entry of entries) office.close(entry.id)
          setChosen(new Set())
          sayMoved(
            entries.length === 1
              ? `Moved "${entries[0]?.title ?? ''}" to the bin`
              : `Moved ${entries.length} items to the bin`,
            changes,
          )
        })
      }),
    )
  }
  const copy = (entry: Entry): void => {
    work.run(
      Effect.map(Effect.andThen(finished(entry.id), library.copy(entry, here.id)), (outcome) => {
        follow(outcome, () => {
          say(`Made a copy of "${entry.title}"`)
        })
      }),
    )
  }
  const itemsFor = (entry: Entry): readonly MenuItem[] => [
    {
      says: 'Open',
      icon: isFile(entry.kind) ? 'file' : 'folder',
      onPress: () => {
        open(entry)
      },
    },
    ...(fixed
      ? []
      : [
          {
            says: 'Rename',
            keys: 'F2',
            lineAbove: true,
            onPress: () => {
              setAsking({ kind: 'rename', entry })
            },
          },
          {
            says: 'Move',
            icon: 'folder' as const,
            onPress: () => {
              setAsking({ kind: 'move', entries: [entry] })
            },
          },
        ]),
    ...(isFile(entry.kind) && !fixed
      ? [
          {
            says: 'Make a copy',
            icon: 'duplicate' as const,
            onPress: () => {
              copy(entry)
            },
          },
        ]
      : []),
    {
      says: 'Move to the bin',
      icon: 'bin',
      danger: true,
      lineAbove: true,
      onPress: () => {
        bin([entry])
      },
    },
  ]
  const choose = (all: readonly Entry[], entry: Entry, how: 'only' | 'also' | 'upTo'): void => {
    const last = all.findIndex((e) => e.id === [...chosen].at(-1)),
      at = all.indexOf(entry)
    if (how === 'only') setChosen(new Set([entry.id]))
    else if (how === 'also' || last < 0)
      setChosen(new Set(chosen.has(entry.id) ? [...chosen].filter((id) => id !== entry.id) : [...chosen, entry.id]))
    else setChosen(new Set([...chosen, ...all.slice(Math.min(at, last), Math.max(at, last) + 1).map((e) => e.id)]))
  }
  const pick = (all: readonly Entry[], entry: Entry): readonly Entry[] =>
    chosen.has(entry.id) ? all.filter((e) => chosen.has(e.id)) : [entry]
  const press =
    (all: readonly Entry[], entry: Entry) =>
    (event: KeyboardEvent<HTMLElement>): void => {
      switch (event.key) {
        case 'ArrowDown':
        case 'ArrowUp':
          event.preventDefault()
          moveToRow(event.currentTarget, event.key === 'ArrowDown' ? 1 : -1)
          break
        case 'F2':
          if (!fixed) setAsking({ kind: 'rename', entry })
          break
        case 'Delete':
        case 'Backspace':
          event.preventDefault()
          bin(pick(all, entry))
          break
        case ' ':
          event.preventDefault()
          choose(all, entry, 'also')
          break
      }
    }
  const dropOn =
    (all: readonly Entry[], entry: Entry) =>
    (event: DragEvent): void => {
      const ids = itemsCarried(event),
        going = all.filter((e) => ids.includes(e.id))
      if (going.length === 0) return
      event.preventDefault()
      work.run(move(going, entry, space.id, space.id))
    }
  return (
    <section
      ref={fixed ? undefined : takesFiles({ over: setOver, files: take })}
      className="ao-files"
      data-over={over ? 'yes' : undefined}
      aria-label={here.title}
    >
      <header className="ao-files-head">
        <h1 className="ao-crumbs">
          {path.map((entry, at) =>
            at === path.length - 1 ? (
              <span key={entry.id}>{entry.title}</span>
            ) : (
              <button
                key={entry.id}
                type="button"
                onClick={() => {
                  office.show({ at: 'files', folder: entry.id })
                }}
              >
                {entry.title}
              </button>
            ),
          )}
        </h1>
        <span className="ao-page-buttons">
          {here.kind === 'workspace' && here.id !== me?.myFiles && me?.mayBeShared === true ? (
            <Press
              says="Share"
              icon="share"
              look="plain"
              onPress={() => {
                setAsking({ kind: 'share' })
              }}
            />
          ) : null}
          {fixed ? null : <NewMenu into={here.id} onFiles={take} />}
        </span>
      </header>
      <Wrong failure={work.failure} />
      {locked === undefined ? null : (
        <AskPassword
          key={locked.name}
          title="This file is locked with a password"
          go="Open"
          onPassword={locked.open}
          onLeave={locked.leave}
        >
          <p>{locked.name}</p>
          <p className="ao-hint">
            We use the password once to open the file and do not keep it. Copies that you download later are not locked
            unless you ask for that.
          </p>
        </AskPassword>
      )}
      {uploads.sending.length + uploads.back.length === 0 ? null : (
        <ul className="ao-sending" aria-label="Files being sent">
          {uploads.sending.map((file) => (
            <li key={file.name} data-failed={file.failure === undefined ? undefined : 'yes'}>
              <span>{file.name}</span>
              <span>{file.failure?.message ?? 'Sending and reading'}</span>
            </li>
          ))}
          {uploads.back.map(({ name, file, draft }) => (
            <li key={draft}>
              <span>{name}</span>
              <span>Came back with changes, which wait as a draft</span>
              <Press
                says="Look at the changes"
                look="plain"
                onPress={() => {
                  office.show({ at: 'review', file, draft })
                }}
              />
            </li>
          ))}
          {uploads.sending.every((file) => file.failure !== undefined) ? (
            <li>
              <Press says="Close this list" onPress={uploads.clear} />
            </li>
          ) : null}
        </ul>
      )}
      <Loads from={library.inside.of(here.id)} says="Getting the files" lines={8}>
        {({ entries, more, coming }) => {
          const sorted = inOrder(entries, order),
            picked = sorted.filter((e) => chosen.has(e.id))
          if (sorted.length === 0)
            return (
              <Nothing title="Nothing in here yet">
                {fixed ? null : <p>Drop Excel, PowerPoint, Word, CSV or TSV files here, or make a new one</p>}
              </Nothing>
            )
          return (
            <>
              <div className="ao-chosen" data-some={picked.length > 0 ? 'yes' : undefined}>
                {picked.length === 0 ? (
                  <>
                    <span>{coming === true ? '' : sorted.length === 1 ? '1 item' : `${sorted.length} items`}</span>
                    <NewestFirst />
                  </>
                ) : (
                  <>
                    <span>{picked.length} chosen</span>
                    {fixed ? null : (
                      <Press
                        says="Move"
                        icon="folder"
                        onPress={() => {
                          setAsking({ kind: 'move', entries: picked })
                        }}
                      />
                    )}
                    <Press
                      says="Move to the bin"
                      icon="bin"
                      onPress={() => {
                        bin(picked)
                      }}
                    />
                    <Press
                      says="Choose none"
                      onPress={() => {
                        setChosen(new Set())
                      }}
                    />
                  </>
                )}
              </div>
              <Rows of={sorted}>
                {(entry) => {
                  const { kind } = entry
                  return (
                    <EntryRow
                      key={entry.id}
                      entry={entry}
                      moments={moments}
                      chosen={chosen.has(entry.id)}
                      items={itemsFor(entry)}
                      onOpen={() => {
                        open(entry)
                      }}
                      onNear={() => {
                        if (kind === 'folder' || kind === 'workspace') library.inside.near(entry.id)
                        else prepare(kind)
                      }}
                      onChoose={(how) => {
                        choose(sorted, entry, how)
                      }}
                      onKey={press(sorted, entry)}
                      onCarry={
                        fixed
                          ? undefined
                          : (event) => {
                              carryItems(
                                event,
                                pick(sorted, entry).map((e) => e.id),
                              )
                            }
                      }
                      onDrop={kind === 'folder' ? dropOn(sorted, entry) : undefined}
                      onDragOver={
                        kind === 'folder'
                          ? (event) => {
                              if (carriesItems(event)) event.preventDefault()
                            }
                          : undefined
                      }
                    />
                  )
                }}
              </Rows>
              {more ? (
                <p className="ao-hint">Only the first {entries.length} by name are shown. Search finds the rest</p>
              ) : null}
            </>
          )
        }}
      </Loads>
      {over ? <div className="ao-drop-here">Drop to add to &quot;{here.title}&quot;</div> : null}
      {asking?.kind === 'rename' ? (
        <AskName
          title="Rename"
          label="Name"
          initialName={asking.entry.title}
          go="Rename"
          most={isFile(asking.entry.kind) ? 255 : 100}
          onName={(name) =>
            Effect.map(library.rename(asking.entry, name, space.id), (outcome) => {
              follow(outcome, () => undefined)
            })
          }
          onLeave={leave}
        />
      ) : null}
      <Suspense fallback={<Soon onLeave={leave} />}>
        {asking?.kind === 'share' ? <Sharing entry={space} onLeave={leave} /> : null}
        {asking?.kind === 'move' ? <MoveTo entries={asking.entries} initialPath={path} onLeave={leave} /> : null}
      </Suspense>
    </section>
  )
}
