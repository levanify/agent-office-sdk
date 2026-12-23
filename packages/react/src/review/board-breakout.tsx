import { useState, type ReactNode } from 'react'
import { roomScreen } from '@office/core'
import { Press, Question } from '@office/draw/editor'
import type { z } from 'zod'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import type { Calls, InputOf } from '../connection/calls.ts'
import { Failure } from '../connection/failure.ts'
import { outcomeOf } from '../connection/library.ts'
import { Wrong } from '../controls/loads.tsx'

type Command = Extract<InputOf<'session'>['command'], { readonly action: 'board.breakout' }>
type Group = Extract<Command, { readonly step: 'start' }>['groups'][number]
interface Session {
  readonly session: string
  readonly sequence: number
  readonly expires: string
  readonly screen: z.output<typeof roomScreen>
}
interface Option {
  readonly id: string
  readonly label: string
}
interface Choices {
  readonly id: string
  readonly revision: number
  readonly options: readonly Option[]
  readonly next: string | undefined
}
interface Props {
  readonly id: string
  readonly revision: number
  readonly active: string | undefined
  readonly owner: boolean
  readonly calls: Calls
}
const action = 'board.breakout'
function FrameLabel({
  initialLabel,
  busy,
  save,
}: {
  readonly initialLabel: string
  readonly busy: boolean
  readonly save: (label: string) => void
}) {
  const [label, write] = useState(initialLabel)
  return (
    <div className="ao-board-fields">
      <label>
        Room frame label
        <input
          className="ao-input"
          value={label}
          maxLength={2048}
          disabled={busy}
          onChange={(e) => write(e.currentTarget.value)}
        />
      </label>
      <Press
        says="Save room frame"
        off={busy || label === initialLabel || label.trim() === ''}
        onPress={() => save(label)}
      />
    </div>
  )
}
export function BoardBreakout({ id, revision, active, owner, calls }: Props): ReactNode {
  const [open, toggle] = useState(false)
  const [room, enter] = useState('')
  const [choices, show] = useState<Choices>()
  const [frames, select] = useState<string[]>([])
  const [people, write] = useState('')
  const [groups, assign] = useState<Group[]>([])
  const [meeting, display] = useState<Session>()
  const { finished, follow } = useConnection()
  const work = useWork()
  const reset = () => {
    show(undefined)
    write('')
    select([])
    enter('')
  }
  const clear = () => {
    reset()
    display(undefined)
    assign([])
    toggle(false)
    work.clear()
  }
  const send = async (command: Command) => {
    await finished(id)
    const response = await calls.act('session', { id, command })
    if (response.status === 'closed' || command.step === 'leave') {
      clear()
      return
    }
    const { session, sequence, expires } = response
    display({ session, sequence, expires, screen: roomScreen.parse(response.screen) })
    assign([])
    reset()
  }
  const run = (command: Command) => work.run(() => send(command))
  const inspect = () => run({ action, step: 'inspect' })
  const leave = () => {
    if (work.busy) return
    if (meeting?.screen.current) run({ action, step: 'leave', session: meeting.session, sequence: meeting.sequence })
    else clear()
  }
  const read = (page?: Choices) =>
    work.run(async () => {
      const target = room.trim()
      const response = await calls.act('fetch', {
        id: target,
        what: 'object',
        limit: 100,
        ...(page?.next !== undefined ? { after: page.next } : {}),
      })
      if (page && page.revision !== response.revision) throw new Failure('changed_since', 'Find the room frames again.')
      const options = (response.objects ?? []).flatMap((item) =>
        item.frame?.parent === null && !item.frame.hidden ? [{ id: item.id, label: item.text ?? item.id }] : [],
      )
      if (!page) select([])
      show({ id: target, revision: response.revision, options, next: response.next })
    })
  const members = people
    .split(',')
    .map((member) => member.trim())
    .filter(Boolean)
  const add = () => {
    if (!choices) return
    assign([...groups, { id: choices.id, revision: choices.revision, frames, members }])
    reset()
  }
  const save = (item: Option, label: string) =>
    work.run(async () => {
      const current = meeting?.screen.current
      if (!meeting || !current) return
      const view = await calls.act('fetch', { id: current.id, what: 'object', place: item.id })
      const result = await calls.act('edit', {
        id: current.id,
        boardRoom: { id, session: meeting.session, sequence: meeting.sequence },
        exactRevision: true,
        baseRevision: current.revision,
        request: view.request,
        seen: [view.seen],
        edits: [{ edit: 'renameFrame', id: item.id, label }],
      })
      if (result.approvalUrl !== undefined) follow(outcomeOf(result.approvalUrl), inspect)
      else await send({ action, step: 'inspect' })
    })
  if (!open) return <Press says="Breakout rooms" onPress={() => toggle(true)} />
  const current = meeting?.screen.current
  return (
    <Question
      title="Breakout rooms"
      onLeave={leave}
      buttons={
        <>
          <Press says={current ? 'Return to main Board' : 'Close'} off={work.busy} onPress={leave} />
          {meeting?.screen.host ? (
            <Press
              says="End rooms"
              off={work.busy}
              onPress={() => run({ action, step: 'close', session: meeting.session, sequence: meeting.sequence })}
            />
          ) : null}
          {current && work.failure ? <Press says="Close window" onPress={clear} /> : null}
        </>
      }
    >
      <p>
        Each room uses a separate Board. Assignments leave file access unchanged. Everyone who can read a room Board can
        see its saved work.
      </p>
      <Press says={meeting ? 'Refresh rooms' : 'Find my rooms'} off={work.busy} onPress={inspect} />
      {work.failure ? <Wrong failure={work.failure} /> : null}
      {meeting ? (
        <>
          <p>Rooms end at {new Date(meeting.expires).toLocaleTimeString()}</p>
          {!work.failure ? (
            <>
              {meeting.screen.groups.map((g) => (
                <Press
                  key={g.id}
                  says={g.id === current?.id ? 'In ' + g.title : 'Join ' + g.title}
                  off={work.busy || g.id === current?.id}
                  onPress={() =>
                    run({
                      action,
                      step: 'join',
                      session: meeting.session,
                      sequence: meeting.sequence,
                      revision,
                      room: g.id,
                      ...(active !== undefined ? { mainFrame: active } : {}),
                    })
                  }
                />
              ))}
              {current?.frames.map((item) =>
                item.locked ? (
                  <p key={item.id}>{item.label} · Locked</p>
                ) : (
                  <FrameLabel
                    key={item.id + current.revision}
                    initialLabel={item.label}
                    busy={work.busy}
                    save={(label) => save(item, label)}
                  />
                ),
              )}
            </>
          ) : null}
        </>
      ) : owner ? (
        <>
          <p>Choose Boards you own and enter the existing editors of both Boards, separated by commas.</p>
          <div className="ao-board-fields">
            <label>
              Room Board ID
              <input
                className="ao-input"
                value={room}
                disabled={work.busy}
                onChange={(e) => {
                  enter(e.currentTarget.value)
                  show(undefined)
                  select([])
                }}
              />
            </label>
            <Press
              says="Find room frames"
              off={work.busy || room.trim() === '' || room.trim() === id || groups.some((g) => g.id === room.trim())}
              onPress={() => read()}
            />
          </div>
          {choices ? (
            <>
              <p>Choose up to 64 visible top-level frames.</p>
              {choices.options.map((f) => (
                <label key={f.id}>
                  <input
                    type="checkbox"
                    disabled={work.busy || (!frames.includes(f.id) && frames.length >= 64)}
                    checked={frames.includes(f.id)}
                    onChange={(e) =>
                      select(e.currentTarget.checked ? [...frames, f.id] : frames.filter((x) => x !== f.id))
                    }
                  />
                  {f.label === '' ? f.id : f.label}
                </label>
              ))}
              {choices.next !== undefined ? (
                <Press says="Next frames" off={work.busy} onPress={() => read(choices)} />
              ) : null}
              <div className="ao-board-fields">
                <label>
                  Participants
                  <input
                    className="ao-input"
                    value={people}
                    disabled={work.busy}
                    onChange={(e) => write(e.currentTarget.value)}
                  />
                </label>
                <Press
                  says="Add room"
                  off={
                    work.busy ||
                    groups.length >= 12 ||
                    frames.length === 0 ||
                    members.length === 0 ||
                    members.length > 64
                  }
                  onPress={add}
                />
              </div>
            </>
          ) : null}
          {groups.map((g) => (
            <div key={g.id}>
              {g.id} · {g.frames.length} frames · {g.members.join(', ')}
              <Press says="Remove room" off={work.busy} onPress={() => assign(groups.filter((a) => a.id !== g.id))} />
            </div>
          ))}
          <Press
            says="Start rooms"
            off={work.busy || groups.length === 0}
            onPress={() => run({ action, step: 'start', revision, groups })}
          />
        </>
      ) : null}
    </Question>
  )
}
