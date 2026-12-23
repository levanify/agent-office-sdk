import { useState, type ReactNode } from 'react'
import { boardScreen } from '@office/core'
import { Press, Question } from '@office/draw/editor'
import type { z } from 'zod'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import type { Calls, InputOf } from '../connection/calls.ts'
import { Failure } from '../connection/failure.ts'
import { outcomeOf } from '../connection/library.ts'
import { Wrong } from '../controls/loads.tsx'
type Command = Extract<InputOf<'session'>['command'], { readonly action: 'board.brainstorm' }>
interface Batch {
  readonly session: string
  readonly sequence: number
  readonly expires: string
  readonly screen: z.output<typeof boardScreen>
}
interface Props {
  readonly id: string
  readonly revision: number
  readonly center: { readonly x: number; readonly y: number }
  readonly calls: Calls
}
export function BoardBrainstorm({ id, revision, center, calls }: Props): ReactNode {
  const [open, toggle] = useState(false)
  const [batch, show] = useState<Batch>()
  const [text, write] = useState(''),
    [at, setTime] = useState('')
  const [agreed, confirm] = useState(false)
  const work = useWork()
  const { finished, follow } = useConnection()
  const leave = () => {
    confirm(false)
    toggle(false)
  }
  const clear = () => {
    show(undefined)
    write('')
    setTime('')
    leave()
  }
  const send = (command: Command) =>
    work.run(async () => {
      confirm(false)
      await finished(id)
      const reply = await calls.act('session', { id, command })
      if (reply.status === 'closed') {
        clear()
        return
      }
      show({
        session: reply.session,
        sequence: reply.sequence,
        expires: reply.expires,
        screen: boardScreen.parse(reply.screen),
      })
      write('')
    })
  const action = 'board.brainstorm'
  const mutate = (step: 'undo' | 'redo' | 'close') => {
    if (batch) send({ action, step, session: batch.session, sequence: batch.sequence, revision })
  }
  const add = () => {
    if (!batch) return
    const { screen, session, sequence } = batch
    const count = screen.edits.length
    const frame = {
      edit: 'addFrame',
      label: text.trim(),
      x: center.x - 100 + (count % 3) * 220,
      y: center.y - 60 + Math.floor(count / 3) * 140,
      width: 200,
      height: 120,
      clip: true,
    } as const
    send({ action, step: 'set', session, sequence, revision, edits: [...screen.edits, frame] })
  }
  const publish = () =>
    work.run(async () => {
      if (!batch || !agreed) return
      confirm(false)
      await finished(id)
      const current = await calls.act('fetch', { id, what: 'outline' })
      if (current.revision !== revision || batch.screen.revision !== revision)
        throw new Failure('changed_since', 'Refresh the batch and review this Board first.')
      const result = await calls.act('edit', {
        id,
        boardReveal: { session: batch.session, sequence: batch.sequence, scope: 'board' },
        exactRevision: true,
        baseRevision: revision,
        request: current.request,
        seen: [current.seen],
        edits: batch.screen.edits,
      })
      if (result.approvalUrl !== undefined) follow(outcomeOf(result.approvalUrl), clear)
      else clear()
    })
  if (!open) return <Press says="Private brainstorm" onPress={() => toggle(true)} />
  return (
    <Question
      title="Private brainstorm"
      onLeave={leave}
      buttons={
        <>
          <Press says="Close" look="plain" onPress={leave} />
          {batch ? (
            <Press
              says="Reveal on Board"
              look="main"
              off={work.busy || !agreed || batch.screen.edits.length === 0 || batch.screen.revision !== revision}
              onPress={publish}
            />
          ) : null}
        </>
      }
    >
      <p>
        Only this signed-in session can see the notes until you reveal them. Inactive batches expire after 20 minutes.
      </p>
      {batch ? (
        <>
          <p>
            Expires {new Date(batch.expires).toLocaleTimeString()}
            {batch.screen.revealAt !== undefined
              ? ' · Reveal after ' + new Date(batch.screen.revealAt).toLocaleTimeString()
              : ''}
          </p>
          <ol>
            {batch.screen.edits.map((edit, i) => (
              <li key={i}>{edit.label}</li>
            ))}
          </ol>
          <label>
            Private note
            <input
              className="ao-input"
              value={text}
              maxLength={2048}
              disabled={work.busy}
              onChange={(e) => {
                confirm(false)
                write(e.currentTarget.value)
              }}
            />
          </label>
          <div className="ao-board-fields">
            <Press
              says="Keep private"
              onPress={add}
              off={work.busy || text.trim() === '' || batch.screen.edits.length >= 32}
            />
            <Press says="Undo private note" onPress={() => mutate('undo')} off={work.busy || !batch.screen.canUndo} />
            <Press says="Redo private note" onPress={() => mutate('redo')} off={work.busy || !batch.screen.canRedo} />
            <Press
              says="Refresh batch"
              onPress={() => send({ action, step: 'inspect', session: batch.session })}
              off={work.busy}
            />
            <Press says="Discard batch" onPress={() => mutate('close')} off={work.busy} />
          </div>
          {batch.screen.revision !== revision ? (
            <p role="alert">The Board changed. Refresh the batch before sharing.</p>
          ) : null}
          <label>
            <input
              type="checkbox"
              checked={agreed}
              disabled={work.busy}
              onChange={(e) => confirm(e.currentTarget.checked)}
            />
            Share with everyone who can read this Board
          </label>
        </>
      ) : (
        <>
          <label>
            Earliest reveal (optional)
            <input
              type="datetime-local"
              className="ao-input"
              value={at}
              onChange={(e) => setTime(e.currentTarget.value)}
            />
          </label>
          <Press
            says="Start private batch"
            look="main"
            off={work.busy}
            onPress={() =>
              send({
                action,
                step: 'start',
                revision,
                scope: 'board',
                ...(at === '' ? {} : { revealAt: new Date(at).toISOString() }),
              })
            }
          />
        </>
      )}
      {work.failure ? <Wrong failure={work.failure} /> : null}
    </Question>
  )
}
