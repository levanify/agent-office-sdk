import { useState, type ReactNode, type SubmitEvent } from 'react'
import { Press, Question } from '@office/draw/editor'
import type { Me, NewSigningKey } from '../connection/person-pages.ts'
import { Loads, Wrong } from '../controls/loads.tsx'
import { Sure } from '../controls/sure.tsx'
import { ToCopy } from '../controls/to-copy.tsx'
import { useMoments } from '../hooks/moment.ts'
import { originOf, saveText } from '../hooks/page.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import { ThisOrganisation } from './settings-organisation.tsx'
import { Invites, Left, Ownerless, People, Teams } from './settings-people.tsx'

export function SettingsScreen({ me }: { readonly me: Me }): ReactNode {
  return <section className="ao-page" aria-label="Settings"><h1>Settings</h1><Agents me={me} />{me.administrator ? <><People me={me} /><Left /><Teams /><Invites /><Ownerless /><SigningKeys /><ThisOrganisation me={me} /></> : null}</section>
}
function Agents({ me }: { readonly me: Me }): ReactNode {
  const { keys, pages } = useConnection(), { settings } = useOffice(), work = useWork(), moments = useMoments(), [name, setName] = useState(''), [onlyReads, setOnlyReads] = useState(false), [made, setMade] = useState<string | undefined>(undefined)
  const add = (event: SubmitEvent<HTMLFormElement>): void => { event.preventDefault(); if (name.trim() !== '') work.run(async () => { setMade(await pages.makeKey(name.trim(), onlyReads)); setName(''); await keys.refresh() }) }
  return <section className="ao-part">
    <h2>Agents and apps</h2><p>An agent works as you, and never sees more than you do. Give it this address. An app such as Claude then asks you by itself. Anything else needs a key of its own.</p>
    <ToCopy says="the address" text={me.mcp ?? `${originOf(settings.server)}/mcp`} />
    <form className="ao-share-add" onSubmit={add}><input className="ao-input" aria-label="Name for the new key" placeholder="Name, such as Claude on my laptop" value={name} maxLength={100} onChange={(event) => { setName(event.currentTarget.value) }} /><label className="ao-check"><input type="checkbox" checked={onlyReads} onChange={() => { setOnlyReads(!onlyReads) }} /><span>Only read</span></label><button type="submit" className="ao-press" data-look="plain" disabled={work.busy || name.trim() === ''}>Make a key</button></form>
    <Wrong failure={work.failure} />
    <Loads from={keys} says="Getting your keys" lines={2}>{(sessions) => { const all = sessions.filter((session) => session.kind !== 'web'); return all.length === 0 ? <p className="ao-hint">Nothing is connected</p> : <ul className="ao-people">{all.map((key) => <li key={key.id}><span className="ao-who"><b>{key.name}</b><small>{[key.onlyReads ? 'Only reads' : 'Reads and edits', key.startedAt === undefined ? undefined : `made ${moments.ago(key.startedAt)}`].filter((x) => x !== undefined).join(', ')}</small></span><Press says="End" off={work.busy} onPress={() => { work.run(async () => { await pages.endKey(key.id); await keys.refresh() }) }} /></li>)}</ul> }}</Loads>
    {made === undefined ? null : <Question title="Your new key" onLeave={() => { setMade(undefined) }} buttons={<Press says="Done" look="main" onPress={() => { setMade(undefined) }} />}><p>Copy it now. It is not shown again.</p><ToCopy says="the key" text={made} /></Question>}
  </section>
}
function SigningKeys(): ReactNode {
  const { signingKeys, pages } = useConnection(), work = useWork(), moments = useMoments(), [name, setName] = useState(''), [made, setMade] = useState<NewSigningKey | undefined>(undefined), [ending, setEnding] = useState<{ readonly id: string; readonly name: string } | undefined>(undefined)
  const add = (event: SubmitEvent<HTMLFormElement>): void => { event.preventDefault(); if (name.trim() !== '') work.run(async () => { setMade(await pages.makeSigningKey(name.trim())); setName(''); await signingKeys.refresh() }) }, leave = (): void => { setMade(undefined) }
  return <section className="ao-part">
    <h2>Keys for your own application</h2><p>With a signing key, your application says who is signed in, and its people need no password here. Each application gets its own key.</p>
    <form className="ao-share-add" onSubmit={add}><input className="ao-input" aria-label="Name of your application" placeholder="Name of your application" value={name} maxLength={100} onChange={(event) => { setName(event.currentTarget.value) }} /><button type="submit" className="ao-press" data-look="plain" disabled={work.busy || name.trim() === ''}>Make a signing key</button></form>
    <Wrong failure={work.failure} />
    <Loads from={signingKeys} says="Getting the signing keys" lines={2}>{(all) => all.length === 0 ? <p className="ao-hint">There is no signing key</p> : <ul className="ao-people">{all.map((key) => <li key={key.id}><span className="ao-who"><b>{key.name}</b><small>Made {moments.ago(key.madeAt)}</small></span><Press says="End" off={work.busy} onPress={() => { setEnding(key) }} /></li>)}</ul>}</Loads>
    {made === undefined ? null : <Question title="Your new signing key" onLeave={leave} buttons={<><Press says="Done" look="plain" onPress={leave} /><Press says="Save as a file" look="main" onPress={() => { saveText('office-key.json', `${JSON.stringify(made, undefined, 2)}\n`) }} /></>}><p>Save it now, and put it on your server. It is not shown again. Whoever has it can sign in as anybody in your organisation.</p></Question>}
    {ending === undefined ? null : <Sure title={`End the key "${ending.name}"?`} go="End the key" danger onYes={async () => { await pages.endSigningKey(ending.id); await signingKeys.refresh() }} onLeave={() => { setEnding(undefined) }}><p>The application that uses it cannot sign anybody in any more.</p></Sure>}
  </section>
}
