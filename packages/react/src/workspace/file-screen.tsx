import { Effect } from 'effect'
import { useState, type ReactNode } from 'react'
import { atLeast, type PersonHere } from '@office/core'
import type { HasMargin } from '@office/draw'
import { IconPress, Press } from '@office/draw/editor'
import type { Opened } from '../connection/connection.ts'
import type { Ended, WorkHost } from '../connection/file-connection.ts'
import { AskName } from '../controls/ask-name.tsx'
import { Face } from '../controls/face.tsx'
import { KindIcon } from '../controls/kind-icon.tsx'
import { Nothing, Trouble, Waiting } from '../controls/loads.tsx'
import { PreviewNotice } from '../controls/preview-notice.tsx'
import { loadPageAgain } from '../hooks/load-page-again.ts'
import { useConnection, useMe, useOffice } from '../hooks/use-office.ts'
import { usePart, useStore } from '../hooks/use-store.ts'
import { useTitle } from '../hooks/use-title.ts'
import { CommentsPanel } from '../review/comments-panel.tsx'
import { ArtifactDownloads } from '../review/artifact-downloads.tsx'
import { Downloads } from '../review/downloads.tsx'
import { HistoryPanel } from '../review/history-panel.tsx'
import { KeptWithout, KeptWords } from '../review/kept-words.tsx'
import { LostNotice } from '../review/lost-notice.tsx'
import { SignedNotice } from '../review/signed-notice.tsx'
import { SourcesPanel, SourceShown } from '../review/sources-panel.tsx'
import { Sharing } from '../controls/sharing.tsx'
import { FileStatus } from './file-status.tsx'

type AddressOf = (anchor: string) => string | undefined
type Beside = 'comments' | 'history' | 'sources'
const endings: Readonly<Record<Ended, { readonly title: string; readonly text: string }>> = {
  checking: {
    title: 'Looking whether you can still open this file',
    text: 'The connection was ended. The file comes back by itself if you can still open it',
  },
  no_access: {
    title: 'You cannot open this file any more',
    text: 'Its owner changed who has access. Ask them if you need it',
  },
  deleted: {
    title: 'This file is in the bin',
    text: 'Somebody moved it there. Its owner can bring it back for 30 days',
  },
  unreadable: { title: 'This page is out of date', text: 'Reload it to get the current version' },
}
const tooLarge = {
  title: 'This file is too large for this server',
  text: 'You can still download it, and an agent can still read it. To show it to others, upload it into a workspace that is shared with them. To change it here, split it into smaller files',
} as const
const facesShown = 4

export function FileScreen({ id }: { readonly id: string }): ReactNode {
  const connection = useConnection(),
    office = useOffice(),
    now = useStore(connection.file(id))
  switch (now.state) {
    case 'opening':
      return (
        <div className="ao-file">
          <KeptWithout id={id} />
          <Waiting says="Opening the file" lines={10} />
        </div>
      )
    case 'failed':
      return (
        <div className="ao-file">
          <Nothing title="This file cannot be opened">
            <Trouble
              failure={now.failure}
              onAgain={
                now.failure.reason === 'old_page'
                  ? undefined
                  : () => {
                      connection.again(id)
                    }
              }
            />
            {now.failure.reason === 'old_page' ? (
              <Press says="Load the page again" look="main" onPress={loadPageAgain} />
            ) : null}
            <KeptWithout id={id} />
            <Press
              says="Close it"
              onPress={() => {
                office.close(id)
              }}
            />
          </Nothing>
        </div>
      )
    case 'open':
      return <OpenFile id={id} opened={now.opened} />
  }
}
function OpenFile({ id, opened }: { readonly id: string; readonly opened: Opened }): ReactNode {
  const { host, editor } = opened,
    office = useOffice(),
    place = usePart(office.places, (places) => places[id]),
    [beside, setBeside] = useState<Beside | undefined>(undefined),
    { ended, isTooLarge, notices, source, kind, hasRole, uploaded } = useStore(host)
  const toggle = (which: Beside) => (): void => {
      host.showSource(undefined)
      setBeside(beside === which ? undefined : which)
    },
    leave = (): void => {
      setBeside(undefined)
    }
  const ending = isTooLarge === true ? tooLarge : ended === undefined ? undefined : endings[ended]
  if (ending !== undefined)
    return (
      <div className="ao-file">
        <Nothing title={ending.title}>
          <p>{ending.text}</p>
          <KeptWords host={host} />
          {isTooLarge === true && kind !== 'pdf' ? (
            <Downloads id={id} kind={kind} full={atLeast(hasRole, 'editor')} uploaded={uploaded} place={place} />
          ) : null}
          <Press
            says="Close it"
            look="plain"
            onPress={() => {
              office.close(id)
            }}
          />
        </Nothing>
      </div>
    )
  return (
    <div className="ao-file">
      <FileHead
        id={id}
        host={host}
        place={place}
        beside={source === undefined ? beside : undefined}
        onToggle={toggle}
      />
      {notices.length === 0 ? null : (
        <ul className="ao-notices">
          {notices.map((notice) => (
            <li key={notice.id} role="alert">
              <span>{notice.message}</span>
              <IconPress
                says="Close this message"
                icon="close"
                onPress={() => {
                  host.forget(notice.id)
                }}
              />
            </li>
          ))}
        </ul>
      )}
      <SignedNotice host={host} />
      <LostNotice host={host} />
      <KeptWords host={host} />
      <div className="ao-file-body">
        <div className="ao-editor">{editor()}</div>
        {source === undefined ? (
          <>
            {beside === 'comments' ? <CommentsPanel host={host} place={place} onClose={leave} /> : null}
            {beside === 'history' ? <FileHistory host={host} onClose={leave} /> : null}
            {beside === 'sources' ? <SourcesPanel host={host} place={place} onClose={leave} /> : null}
          </>
        ) : (
          <SourceShown
            source={source}
            onClose={() => {
              host.showSource(undefined)
            }}
          />
        )}
      </div>
    </div>
  )
}
function FileHistory({
  host,
  onClose,
}: {
  readonly host: WorkHost<HasMargin>
  readonly onClose: () => void
}): ReactNode {
  const { id, revision, role, kind } = useStore(host)
  return (
    <HistoryPanel
      kind={kind}
      id={id}
      revision={revision}
      mayChange={atLeast(role, 'editor')}
      onGoTo={host.goTo}
      onClose={onClose}
    />
  )
}
function atPlace({ name, place }: PersonHere, addressOf: AddressOf): string {
  const address = place === undefined ? undefined : addressOf(place)
  return address === undefined ? name : `${name}, at ${address}. Go there`
}
interface Head {
  readonly id: string
  readonly host: WorkHost<HasMargin>
  readonly place: string | undefined
  readonly beside: Beside | undefined
  readonly onToggle: (which: Beside) => () => void
}
function FileHead({ id, host, place, beside, onToggle }: Head): ReactNode {
  const { library, follow } = useConnection(),
    { role, hasRole, uploaded, people, kind, comments, sources, addressOf } = useStore(host),
    { title } = useTitle(id),
    [asking, setAsking] = useState<'name' | 'share' | undefined>(undefined),
    mayBeShared = useMe()?.mayBeShared === true,
    entry = { id, kind, title }
  const open = comments.filter((comment) => comment.open).length,
    leave = (): void => {
      setAsking(undefined)
    }
  return (
    <header className="ao-file-head">
      <KindIcon kind={kind} />
      {atLeast(role, 'editor') ? (
        <button
          type="button"
          className="ao-title"
          title="Rename"
          onClick={() => {
            setAsking('name')
          }}
        >
          {title}
        </button>
      ) : (
        <span className="ao-title">{title}</span>
      )}
      <PreviewNotice kind={kind} />
      <FileStatus host={host} />
      <span className="ao-spread" />
      <Here
        people={people}
        addressOf={addressOf}
        onGo={(person) => {
          if (person.place !== undefined) host.goTo(person.place)
        }}
      />
      {kind !== 'pdf' && atLeast(hasRole, 'commenter') ? (
        <span className="ao-counted">
          <IconPress
            says={open === 0 ? 'Comments' : `Comments, ${open} open`}
            icon="comment"
            on={beside === 'comments'}
            onPress={onToggle('comments')}
          />
          {open === 0 ? null : <small aria-hidden="true">{open}</small>}
        </span>
      ) : null}
      {atLeast(hasRole, 'editor') ? (
        <IconPress says="History" icon="history" on={beside === 'history'} onPress={onToggle('history')} />
      ) : null}
      {kind === 'spreadsheet' && sources.length > 0 ? (
        <IconPress says="Sources" icon="source" on={beside === 'sources'} onPress={onToggle('sources')} />
      ) : null}
      {kind === 'pdf' ? (
        <ArtifactDownloads id={id} original={uploaded && atLeast(hasRole, 'editor')} />
      ) : (
        <Downloads id={id} kind={kind} full={atLeast(hasRole, 'editor')} uploaded={uploaded} place={place} />
      )}
      {hasRole === 'owner' && mayBeShared ? (
        <Press
          says="Share"
          icon="share"
          look="plain"
          onPress={() => {
            setAsking('share')
          }}
        />
      ) : null}
      {asking === 'name' ? (
        <AskName
          title="Rename"
          label="Name"
          initialName={title}
          go="Rename"
          onName={(name) =>
            Effect.map(library.rename(entry, name, ''), (outcome) => {
              follow(outcome, () => undefined)
            })
          }
          onLeave={leave}
        />
      ) : null}
      {asking === 'share' ? <Sharing entry={entry} onLeave={leave} /> : null}
    </header>
  )
}
function Here({
  people,
  addressOf,
  onGo,
}: {
  readonly people: readonly PersonHere[]
  readonly addressOf: AddressOf
  readonly onGo: (person: PersonHere) => void
}): ReactNode {
  if (people.length === 0) return null
  return (
    <ul className="ao-here" aria-label="Who else is here">
      {people.slice(0, facesShown).map((person) => (
        <li key={person.connection}>
          <button
            type="button"
            onClick={() => {
              onGo(person)
            }}
          >
            <Face name={person.name} colour={person.colour} says={atPlace(person, addressOf)} />
          </button>
        </li>
      ))}
      {people.length > facesShown ? <li>{people.length - facesShown} more</li> : null}
    </ul>
  )
}
