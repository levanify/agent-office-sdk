import { useState, type ReactNode, type SubmitEvent } from 'react'
import { Menu, Press, Question } from '@office/draw/editor'
import type { Me } from '../connection/person-pages.ts'
import { Face } from '../controls/face.tsx'
import { Loads, Wrong } from '../controls/loads.tsx'
import { Sure } from '../controls/sure.tsx'
import { ToCopy } from '../controls/to-copy.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { useWork } from '../hooks/use-work.ts'

export function People({ me }: { readonly me: Me }): ReactNode {
  const { people, pages } = useConnection(), work = useWork(), [leaving, setLeaving] = useState<{ readonly id: string; readonly name: string } | undefined>(undefined)
  return <section className="ao-part">
    <h2>People in {me.organisation.name}</h2><Wrong failure={work.failure} />
    <Loads from={people} says="Getting the people">{(all) => <ul className="ao-people">{all.people.map((person) => <li key={person.id}><Face name={person.name} colour={person.colour} /><span className="ao-who"><b>{person.name}{person.id === me.person.id ? ' (you)' : ''}</b><small>{person.email}</small></span>{person.administrator === true ? <span className="ao-hint">Administrator</span> : null}
      {person.id === me.person.id ? null : <Menu says={`More for ${person.name}`} icon="more" items={[{ says: person.administrator === true ? 'Not an administrator any more' : 'Make administrator', off: work.busy, onPress: () => { work.run(async () => { await pages.setAdministrator(person.id, person.administrator !== true); await people.refresh() }) } }, { says: 'Remove from the organisation', danger: true, lineAbove: true, onPress: () => { setLeaving(person) } }]} />}</li>)}</ul>}</Loads>
    {leaving === undefined ? null : <Sure title={`Remove ${leaving.name}?`} go="Remove" danger onYes={async () => { await pages.removePerson(leaving.id); await people.refresh() }} onLeave={() => { setLeaving(undefined) }}><p>They lose access at once, and their sessions and keys end. What they made stays.</p></Sure>}
  </section>
}
export function Teams(): ReactNode {
  const { people, pages } = useConnection(), work = useWork(), [name, setName] = useState(''), [open, setOpen] = useState<string | undefined>(undefined)
  const add = (event: SubmitEvent<HTMLFormElement>): void => { event.preventDefault(); if (name.trim() !== '') work.run(async () => { await pages.makeTeam(name.trim()); setName(''); await people.refresh() }) }
  return <section className="ao-part">
    <h2>Teams</h2><p>Share with a team, and everyone in it has access, also those who join later.</p>
    <form className="ao-share-add" onSubmit={add}><input className="ao-input" aria-label="Name of the new team" placeholder="Name of a new team" value={name} maxLength={100} onChange={(event) => { setName(event.currentTarget.value) }} /><button type="submit" className="ao-press" data-look="plain" disabled={work.busy || name.trim() === ''}>Make a team</button></form>
    <Wrong failure={work.failure} />
    <Loads from={people} says="Getting the teams" lines={2}>{({ people: all, teams, members }) => teams.length === 0 ? <p className="ao-hint">There is no team yet</p> : <ul className="ao-people">{teams.map((team) => {
      const inside = new Set(members.filter((m) => m.team_id === team.id).map((m) => m.person_id))
      return <li key={team.id} className="ao-team"><div><span className="ao-who"><b>{team.name}</b><small>{inside.size === 1 ? '1 person' : `${inside.size} people`}</small></span><Press says={open === team.id ? 'Done' : 'Choose people'} onPress={() => { setOpen(open === team.id ? undefined : team.id) }} /></div>
        {open === team.id ? all.map((person) => <label key={person.id} className="ao-check"><input type="checkbox" checked={inside.has(person.id)} disabled={work.busy} onChange={() => { work.run(async () => { await pages.putInTeam(team.id, person.id, !inside.has(person.id)); await people.refresh() }) }} /><span>{person.name}</span></label>) : null}</li>
    })}</ul>}</Loads>
  </section>
}
export function Invites(): ReactNode {
  const { invites, pages } = useConnection(), work = useWork(), [email, setEmail] = useState(''), [administrator, setAdministrator] = useState(false), [made, setMade] = useState<string | undefined>(undefined)
  const add = (event: SubmitEvent<HTMLFormElement>): void => { event.preventDefault(); if (email.trim() !== '') work.run(async () => { setMade(await pages.invite(email.trim(), administrator)); setEmail(''); await invites.refresh() }) }
  return <section className="ao-part">
    <h2>Invitations</h2><p>An invitation works once, for 7 days, and only for this address.</p>
    <form className="ao-share-add" onSubmit={add}><input className="ao-input" type="email" aria-label="Email address to invite" placeholder="Email address" value={email} onChange={(event) => { setEmail(event.currentTarget.value) }} /><label className="ao-check"><input type="checkbox" checked={administrator} onChange={() => { setAdministrator(!administrator) }} /><span>Administrator</span></label><button type="submit" className="ao-press" data-look="plain" disabled={work.busy || email.trim() === ''}>Invite</button></form>
    <Wrong failure={work.failure} />
    <Loads from={invites} says="Getting the invitations" lines={2}>{(all) => all.length === 0 ? <p className="ao-hint">Nobody is invited at the moment</p> : <ul className="ao-people">{all.map((invite) => <li key={invite.id}><span className="ao-who"><b>{invite.email}</b><small>{invite.usedAt === undefined ? 'Not used yet' : 'Accepted'}{invite.administrator ? ', as administrator' : ''}</small></span>{invite.usedAt === undefined ? <Press says="Withdraw" off={work.busy} onPress={() => { work.run(async () => { await pages.endInvite(invite.id); await invites.refresh() }) }} /> : null}</li>)}</ul>}</Loads>
    {made === undefined ? null : <Question title="Send this link" onLeave={() => { setMade(undefined) }} buttons={<Press says="Done" look="main" onPress={() => { setMade(undefined) }} />}><p>We do not send email from here. Copy the link and send it yourself.</p><ToCopy says="the link" text={made} /></Question>}
  </section>
}
export function Left(): ReactNode {
  const { people, pages } = useConnection(), known = useStore(people), work = useWork(), left = known.state === 'ready' ? known.value.left : []
  return left.length === 0 ? null : <section className="ao-part">
    <h2>People who left</h2><Wrong failure={work.failure} />
    <ul className="ao-people">{left.map((person) => <li key={person.id}><span className="ao-who"><b>{person.name}</b><small>{person.email}</small></span><Press says="Let back in" off={work.busy} onPress={() => { work.run(async () => { await pages.letBack(person.id); await people.refresh() }) }} /></li>)}</ul>
  </section>
}
export function Ownerless(): ReactNode {
  const { ownerless, people, pages } = useConnection(), files = useStore(ownerless), known = useStore(people), work = useWork()
  if (files.state !== 'ready' || files.value.length === 0 || known.state !== 'ready') return null
  const all = known.value.people
  return <section className="ao-part">
    <h2>Files without an owner</h2><p>Their owner left. Give each one to somebody, who can then share it.</p><Wrong failure={work.failure} />
    <ul className="ao-people">{files.value.map((file) => <li key={file.id}><span className="ao-who"><b>{file.title}</b></span><Menu says={`Give ${file.title} to somebody`} shown="Give to" items={all.map((person) => ({ says: person.name, off: work.busy, onPress: () => { work.run(async () => { await pages.giveOwner(file.id, person.id); await ownerless.refresh() }) } }))} /></li>)}</ul>
  </section>
}
