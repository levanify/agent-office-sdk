import { Effect } from 'effect'
import { useState, type ReactNode } from 'react'
import { Press, type SheetFrameInput } from '@office/draw/editor'
import { begin } from '@office/draw/editor/effect'
import type { Opened } from '../connection/connection.ts'
import { Office } from '../connection/office.ts'
import { isSaved } from '../connection/standing.ts'
import { useConnection, useOffice, useOfficeView } from '../hooks/use-office.ts'
import { followTable } from '../hooks/follow-table.ts'
import { useStore } from '../hooks/use-store.ts'
import { settled } from '../connection/page-runner.ts'

const back = (frame: Frame, off = false): ReactNode => (
  <Press
    says={frame.parentKind === 'document' ? 'Return to document' : 'Return to slide'}
    onPress={frame.leave}
    off={off}
  />
)
const unavailable = (frame: Frame): ReactNode => (
  <div className="ao-row">
    <p role="alert">Check your access to the linked spreadsheet. It could not be opened.</p>
    {back(frame)}
  </div>
)
interface Frame extends SheetFrameInput {
  readonly leave: () => void
}

interface Pair {
  readonly opened: Opened
  readonly parent: Opened
  readonly frame: Frame
}
function Updates({ opened, parent, frame }: Pair): ReactNode {
  const source = useStore(opened.host),
    target = useStore(parent.host)
  const [watch, follow] = useState<{ readonly begin: () => () => void }>()
  const [message, say] = useState('')
  const { refresh } = frame
  if (refresh === undefined) return null
  const ready =
    source.connected &&
    target.connected &&
    isSaved(source) &&
    isSaved(target) &&
    source.lost.length === 0 &&
    target.lost.length === 0
  const revert = target.revertRefresh?.(frame.at)
  const pause = (): void => {
    follow(undefined)
    say('Automatic updates paused.')
  }
  const enable = (): void => {
    say('Automatic updates stop when you leave the live sheet.')
    follow({
      begin: () =>
        followTable({
          model: opened.host,
          deck: parent.host,
          at: frame.at,
          refresh,
          checked: (revision) => {
            say('Checked spreadsheet revision ' + revision)
          },
          paused: () => {
            follow(undefined)
            say('Automatic updates paused. Review and update the table before enabling again.')
          },
        }),
    })
  }
  return (
    <div className="ao-row" ref={watch?.begin}>
      {watch === undefined ? (
        <>
          <Press
            says={frame.parentKind === 'document' ? 'Update document table' : 'Update slide table'}
            look="main"
            off={!ready}
            onPress={() => {
              refresh(source.revision)
            }}
          />
          {frame.parentKind === 'deck' ? <Press says="Auto-update while open" off={!ready} onPress={enable} /> : null}
        </>
      ) : (
        <Press says="Pause automatic updates" onPress={pause} />
      )}
      {revert === undefined ? null : (
        <Press
          says="Revert table update"
          off={!ready}
          onPress={() => {
            if (watch !== undefined) pause()
            void revert()
          }}
        />
      )}
      {message === '' ? null : <span role="status">{message}</span>}
    </div>
  )
}
function Workbook({ opened, parent, frame }: Pair): ReactNode {
  const current = useStore(opened.host)
  if (current.kind !== 'spreadsheet' || current.ended !== undefined) return unavailable(frame)
  const saved = isSaved(current)
  return (
    <>
      <div className="ao-row">
        <strong>{current.title}</strong>
        <span>{frame.range}</span>
        <span role="status">{saved ? 'Revision ' + current.revision : 'Saving spreadsheet…'}</span>
        {back(frame, !saved)}
      </div>
      <Updates opened={opened} parent={parent} frame={frame} />
      {current.notices.map(({ id, message }) => (
        <span role="alert" key={id}>
          {message}
        </span>
      ))}
      <div className="ao-editor">{opened.editor()}</div>
    </>
  )
}
function Model(frame: Frame): ReactNode {
  const connection = useConnection()
  const file = useStore(connection.file(frame.artifact))
  const parent = useStore(connection.file(frame.parent))
  if (parent.state !== 'open' || file.state === 'failed') return unavailable(frame)
  if (file.state === 'opening')
    return (
      <div className="ao-row">
        <span role="status">Opening spreadsheet…</span>
        {back(frame)}
      </div>
    )
  return <Workbook opened={file.opened} parent={parent.opened} frame={frame} />
}
export function LiveSheet(frame: SheetFrameInput): ReactNode {
  const office = useOffice(),
    { tabs } = useOfficeView()
  const [state, show] = useState<'closed' | 'checking' | 'open' | 'denied'>('closed')
  const leave = (): void => {
    show('closed')
    frame.returnFocus()
  }
  const enter = (): void => {
    show('checking')
    begin(
      Effect.match(settled(Office.openSheetInside(office, frame.parent, frame.artifact, frame.range)), {
        onSuccess: (ok) => {
          show(ok ? 'open' : 'denied')
        },
        onFailure: () => {
          show('denied')
        },
      }),
    )
  }
  if (state === 'closed' || state === 'checking' || (state === 'open' && !tabs.includes(frame.artifact)))
    return (
      <div className="ao-row ao-linked-table">
        <Press says="Edit live sheet" off={state === 'checking'} onPress={enter} />
      </div>
    )
  return (
    <section
      aria-label="Live spreadsheet"
      className="ao-live-sheet"
      onKeyDown={(event) => {
        event.stopPropagation()
      }}
    >
      {state === 'denied' ? unavailable({ ...frame, leave }) : <Model {...frame} leave={leave} />}
    </section>
  )
}
