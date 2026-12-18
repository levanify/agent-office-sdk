import { useState, type ReactNode, type SubmitEvent } from 'react'
import { Menu, Press, Question } from '@office/draw/editor'
import type { Me } from '../connection/person-pages.ts'
import { Loads, Wrong } from '../controls/loads.tsx'
import { Face } from '../controls/face.tsx'
import { Sure } from '../controls/sure.tsx'
import { agoFrom, useNow } from '../hooks/moment.ts'
import { copyText, originOf } from '../hooks/page.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

interface Copied { readonly says: string; readonly text: string }
function ToCopy({ says, text }: Copied): ReactNode {
  const { say } = useConnection(), work = useWork()
  return <div className="ao-to-copy"><code>{text}</code><Press says="Copy" icon="duplicate" look="plain" onPress={() => { work.run(async () => { await copyText(text); say(`Copied ${says}`) }) }} /></div>
}
export function SettingsScreen({ me }: { readonly me: Me }): ReactNode {
  return <section className="ao-page" aria-label="Settings"><h1>Settings</h1><Agents me={me} />{me.administrator ? <><People me={me} /><Teams /><Invites /></> : null}</section>
}
function Agents({ me }: { readonly me: Me }): ReactNode {
  const { keys, pages } = useConnection(), { settings } = useOffice(), work = useWork(), now = useNow(), [name, setName] = useState(''), [onlyReads, setOnlyReads] = useState(false), [made, setMade] = useState<string | undefined>(undefined)
  const add = (event: SubmitEvent<HTMLFormElement>): void => { event.preventDefault(); if (name.trim() !== '') work.run(async () => { setMade(await pages.makeKey(name.trim(), onlyReads)); setName(''); await keys.refresh() }) }
  return <section className="ao-part">
    <h2>Agents</h2><p>An agent works as you, and never sees more than you do. Give it this address and a key of its own.</p>
    <ToCopy says="the address" text={me.mcp ?? `${originOf(settings.server)}/mcp`} />
    <form className="ao-share-add" onSubmit={add}><input className="ao-input" aria-label="Name for the new key" placeholder="Name, such as Claude on my laptop" value={name} maxLength={100} onChange={(event) => { setName(event.currentTarget.value) }} /><label className="ao-check"><input type="checkbox" checked={onlyReads} onChange={() => { setOnlyReads(!onlyReads) }} /><span>Only read</span></label><button type="submit" className="ao-press" data-look="plain" disabled={work.busy || name.trim() === ''}>Make a key</button></form>
    <Wrong failure={work.failure} />
    <Loads from={keys} says="Getting your keys" lines={2}>{(sessions) => { const all = sessions.filter((session) => session.kind !== 'web'); return all.length === 0 ? <p className="ao-hint">No agent is connected</p> : <ul className="ao-people">{all.map((key) => <li key={key.id}><span className="ao-who"><b>{key.name}</b><small>{[key.onlyReads ? 'Only reads' : 'Reads and edits', key.startedAt === undefined ? undefined : `made ${agoFrom(key.startedAt, now)}`].filter((x) => x !== undefined).join(', ')}</small></span><Press says="End" off={work.busy} onPress={() => { work.run(async () => { await pages.endKey(key.id); await keys.refresh() }) }} /></li>)}</ul> }}</Loads>
    {made === undefined ? null : <Question title="Your new key" onLeave={() => { setMade(undefined) }} buttons={<Press says="Done" look="main" onPress={() => { setMade(undefined) }} />}><p>Copy it now. It is not shown again.</p><ToCopy says="the key" text={made} /></Question>}
  </section>
}
function People({ me }: { readonly me: Me }): ReactNode {
  const { people, pages } = useConnection(), work = useWork(), [leaving, setLeaving] = useState<{ readonly id: string; readonly name: string } | undefined>(undefined)
  return <section className="ao-part">
    <h2>People in {me.organisation.name}</h2><Wrong failure={work.failure} />
    <Loads from={people} says="Getting the people">{(all) => <ul className="ao-people">{all.people.map((person) => <li key={person.id}><Face name={person.name} colour={person.colour} /><span className="ao-who"><b>{person.name}{person.id === me.person.id ? ' (you)' : ''}</b><small>{person.email}</small></span>{person.administrator === true ? <span className="ao-hint">Administrator</span> : null}
      {person.id === me.person.id ? null : <Menu says={`More for ${person.name}`} icon="more" items={[{ says: person.administrator === true ? 'Not an administrator any more' : 'Make administrator', off: work.busy, onPress: () => { work.run(async () => { await pages.setAdministrator(person.id, person.administrator !== true); await people.refresh() }) } }, { says: 'Remove from the organisation', danger: true, lineAbove: true, onPress: () => { setLeaving(person) } }]} />}</li>)}</ul>}</Loads>
    {leaving === undefined ? null : <Sure title={`Remove ${leaving.name}?`} go="Remove" danger onYes={async () => { await pages.removePerson(leaving.id); await people.refresh() }} onLeave={() => { setLeaving(undefined) }}><p>They lose access at once, and their sessions and keys end. What they made stays.</p></Sure>}
  </section>
}
function Teams(): ReactNode {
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
function Invites(): ReactNode {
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
