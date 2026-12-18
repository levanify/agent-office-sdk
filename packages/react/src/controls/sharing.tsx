import { useId, useState, type SubmitEvent, type ReactNode } from 'react'
import type { Role } from '@office/core'
import { Choice, Press, Question, type Option } from '@office/draw/editor'
import type { Entry } from '../connection/library.ts'
import type { Access } from '../connection/person-pages.ts'
import { Loads, Wrong } from './loads.tsx'
import { called, thoseToShareWith } from './whom.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { useWork } from '../hooks/use-work.ts'

const roleNames: readonly Option<Role>[] = [{ value: 'viewer', says: 'Can look' }, { value: 'commenter', says: 'Can comment' }, { value: 'editor', says: 'Can edit' }, { value: 'owner', says: 'Owner' }]
type Change = Parameters<ReturnType<typeof useConnection>['share']>[1]

export function Sharing({ entry, onLeave }: { readonly entry: Entry; readonly onLeave: () => void }): ReactNode {
  const { access, people, share, finished } = useConnection(), known = useStore(people), work = useWork(), suggestions = useId()
  const [whom, setWhom] = useState(''), [role, setRole] = useState<Role>('viewer')
  const change = (what: Change, after?: () => void): void => { work.run(async () => { await finished(entry.id); await share(entry.id, what); after?.() }) }
  const all = known.state === 'ready' ? thoseToShareWith(known.value) : [], found = called(whom, all), isSeveral = whom.trim() !== '' && found.is === 'several'
  const add = (event: SubmitEvent<HTMLFormElement>): void => { event.preventDefault(); if (whom.trim() !== '' && found.is === 'one') change({ kind: 'give', to: found.to, role }, () => { setWhom('') }) }
  return <Question title={`Share "${entry.title}"`} onLeave={onLeave} buttons={<Press says="Done" look="main" onPress={onLeave} />}>
    <form className="ao-share-add" onSubmit={add}>
      <input className="ao-input" aria-label="A name, email address or team" placeholder="Name, email or team" list={suggestions} value={whom} onChange={(event) => { setWhom(event.currentTarget.value) }} />
      <datalist id={suggestions}>{all.map((one) => <option key={one.id} value={one.says} />)}</datalist>
      <Choice says="What they can do" value={role} options={roleNames} onChoose={setRole} />
      <button type="submit" className="ao-press" data-look="plain" disabled={work.busy || known.state === 'loading' || isSeveral || whom.trim() === ''}>Share</button>
    </form>
    {isSeveral ? <p className="ao-hint" role="status">More than one here is called {whom.trim()}. Choose one from the list, or type the email address</p> : null}
    <Wrong failure={work.failure} />
    <Loads from={access.of(entry.id)} says="Getting who can open this">{(now) => <>
      <ul className="ao-people">{once(now.people).map((person) => <Who key={`${person.id} ${person.from ?? ''}`} person={person} off={work.busy} onRole={(next) => { change({ kind: 'give', to: person.id, role: next }) }} onRemove={() => { change({ kind: 'remove', from: person.id }) }} />)}</ul>
      {entry.kind === 'workspace' ? null : <label className="ao-check"><input type="checkbox" checked={now.restricted === true} disabled={work.busy} onChange={() => { change({ kind: 'restrict', on: now.restricted !== true }) }} /><span>Only the people named on this file can open it<small>Without this, everyone who can open the workspace can open it too</small></span></label>}
    </>}</Loads>
  </Question>
}
const once = (people: Access['people']): Access['people'] => people.filter((person, at) => people.findIndex((other) => other.id === person.id) === at || person.from === undefined)
function Who({ person, off, onRole, onRemove }: { readonly person: Access['people'][number]; readonly off: boolean; readonly onRole: (role: Role) => void; readonly onRemove: () => void }): ReactNode {
  const own = person.from === undefined
  return <li><span className="ao-who"><b>{person.name}</b><small>{person.from === undefined ? person.email ?? (person.kind === 'team' ? 'Team' : '') : `Through ${person.from}`}</small></span>
    {own ? <><Choice says={`What ${person.name} can do`} value={person.role} options={roleNames} off={off} onChoose={onRole} /><Press says="Remove" off={off} onPress={onRemove} /></> : <span className="ao-hint">{roleNames.find((r) => r.value === person.role)?.says}</span>}</li>
}
