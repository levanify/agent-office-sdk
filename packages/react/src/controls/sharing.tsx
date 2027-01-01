import { Effect } from 'effect'
import '@agent-access/client/share-element'
import { createElement, useState, type ReactNode, type SubmitEvent } from 'react'
import type { Role } from '@office/core'
import { Choice, Press, Question, type Option } from '@office/draw/editor'
import type { Entry } from '../connection/library.ts'
import type { Access, People } from '../connection/person-pages.ts'
import { Loads, Wrong } from './loads.tsx'
import { useConnection, useMe } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

const roleNames: readonly Option<Role>[] = [
  { value: 'viewer', says: 'Can look' },
  { value: 'commenter', says: 'Can comment' },
  { value: 'editor', says: 'Can edit' },
  { value: 'owner', says: 'Owner' },
]
type Change = Parameters<ReturnType<typeof useConnection>['share']>[1]

export function Sharing({ entry, onLeave }: { readonly entry: Entry; readonly onLeave: () => void }): ReactNode {
  const { access, people, share, finished, library } = useConnection(),
    work = useWork(),
    me = useMe(),
    findsPeople = me?.peopleFrom === 'access',
    now = access.of(entry.id)
  const change = (what: Change): void => {
    work.run(Effect.andThen(finished(entry.id), share(entry.id, what)))
  }
  return (
    <Question
      title={`Share "${entry.title}"`}
      onLeave={onLeave}
      buttons={<Press says="Done" look="main" onPress={onLeave} />}
    >
      {findsPeople ? (
        createElement(
          'agent-share',
          {
            src: `/v1/sharing/${encodeURIComponent(entry.id)}`,
            onchange: () => {
              work.run(Effect.all([now.refresh, library.refresh], { concurrency: 'unbounded', discard: true }))
            },
          },
          'Add or change people',
        )
      ) : (
        <Loads from={people} says="Getting the people">
          {(all) => (
            <Add
              people={[
                ...all.people,
                ...(me === undefined ? [] : [{ principal: me.everyone, name: `Everyone in ${me.organisation.name}` }]),
              ]}
              off={work.busy}
              onAdd={(to, role) => {
                change({ kind: 'give', to, role })
              }}
            />
          )}
        </Loads>
      )}
      <Wrong failure={work.failure} />
      <Loads from={now} says="Getting who can open this">
        {({ people: all, restricted }) => (
          <>
            <ul className="ao-people">
              {once(all).map((person) => (
                <Who
                  key={`${person.id} ${person.from ?? ''}`}
                  person={person}
                  off={work.busy}
                  onChange={findsPeople ? undefined : change}
                />
              ))}
            </ul>
            {entry.kind === 'workspace' ? null : (
              <label className="ao-check">
                <input
                  type="checkbox"
                  checked={restricted === true}
                  disabled={work.busy}
                  onChange={() => {
                    change({ kind: 'restrict', on: restricted !== true })
                  }}
                />
                <span>
                  Only the people named on this file can open it
                  <small>
                    Without this, everyone who can open its workspace can open it too. Only you can open your My files
                  </small>
                </span>
              </label>
            )}
          </>
        )}
      </Loads>
    </Question>
  )
}
const once = (people: Access['people']): Access['people'] =>
  people.filter((person, at) => people.findIndex((other) => other.id === person.id) === at || person.from === undefined)
function Add({
  people,
  off,
  onAdd,
}: {
  readonly people: readonly Pick<People['people'][number], 'principal' | 'name'>[]
  readonly off: boolean
  readonly onAdd: (to: string, role: Role) => void
}): ReactNode {
  const [chosen, setTo] = useState<string | undefined>(undefined),
    to = chosen ?? people[0]?.principal ?? '',
    [role, setRole] = useState<Role>('viewer')
  const submit = (event: SubmitEvent<HTMLFormElement>): void => {
    event.preventDefault()
    onAdd(to, role)
  }
  return (
    <form className="ao-share-add" onSubmit={submit}>
      <Choice
        says="Who"
        value={to}
        options={people.map(({ principal, name }) => ({ value: principal, says: name }))}
        off={off}
        onChoose={setTo}
      />
      <Choice says="What they can do" value={role} options={roleNames} off={off} onChoose={setRole} />
      <button type="submit" className="ao-press" data-look="plain" disabled={off || to === ''}>
        Share
      </button>
    </form>
  )
}
function Who({
  person: { id, name, from, role },
  off,
  onChange,
}: {
  readonly person: Access['people'][number]
  readonly off: boolean
  readonly onChange: ((change: Change) => void) | undefined
}): ReactNode {
  return (
    <li>
      <span className="ao-who">
        <b>{name}</b>
        <small>{from === undefined ? '' : `Through ${from}`}</small>
      </span>
      {from !== undefined || onChange === undefined ? (
        <span className="ao-hint">{roleNames.find((r) => r.value === role)?.says}</span>
      ) : (
        <>
          <Choice
            says={`What ${name} can do`}
            value={role}
            options={roleNames}
            off={off}
            onChoose={(next) => {
              onChange({ kind: 'give', to: id, role: next })
            }}
          />
          <Press
            says="Remove"
            off={off}
            onPress={() => {
              onChange({ kind: 'remove', from: id })
            }}
          />
        </>
      )}
    </li>
  )
}
