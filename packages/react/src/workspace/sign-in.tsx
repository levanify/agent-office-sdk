import { useState, type ReactNode, type SubmitEvent } from 'react'
import { Icon, Labelled, Press } from '@office/draw/editor'
import type { Arrival, Way } from '../connection/person-pages.ts'
import { Wrong } from '../controls/loads.tsx'
import { arrivalWords, forgetArrivalWords, hereAfterSignIn } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { useWork } from '../hooks/use-work.ts'
import { AskForTrial, OpenTrial } from './trial.tsx'

const shortest = 12
export function SignIn({ again, why }: { readonly again: boolean; readonly why: string | undefined }): ReactNode {
  const { ways } = useConnection(), known = useStore(ways), [trial, setTrial] = useState(() => arrivalWords().trial), [wants, setWants] = useState(false), days = known.state === 'ready' && !again ? known.value.trial?.days : undefined
  if (trial !== undefined) return <OpenTrial word={trial} onLeave={() => { setTrial(undefined) }} />
  if (wants && days !== undefined) return <AskForTrial days={days} onLeave={() => { setWants(false) }} />
  return <WithAccount again={again} why={why} onTrial={days === undefined ? undefined : () => { setWants(true) }} />
}
function WithAccount({ again, why, onTrial }: { readonly again: boolean; readonly why: string | undefined; readonly onTrial: (() => void) | undefined }): ReactNode {
  const { session, ways } = useConnection(), known = useStore(ways), [words] = useState(arrivalWords), [isNew, setNew] = useState(words.key !== undefined || words.invite !== undefined), work = useWork()
  const [email, setEmail] = useState(words.email ?? ''), [password, setPassword] = useState(''), [name, setName] = useState(''), [key, setKey] = useState(words.key ?? words.invite ?? '')
  const linked = words.key !== undefined || words.invite !== undefined, joins = !isNew && words.invite !== undefined
  const submit = (event: SubmitEvent<HTMLFormElement>): void => {
    event.preventDefault()
    work.run(async () => {
      const address = email.trim()
      if (isNew) await session.begin(key.trim(), address, name.trim(), password)
      else if (words.invite === undefined) await session.signIn(address, password)
      else await session.begin(words.invite, address, address, password)
      forgetArrivalWords()
    })
  }
  return <form className="ao-sign-in" onSubmit={submit}>
    <p className="ao-brand"><Icon name="sheet" />Agent Office</p>
    <h1>{isNew ? 'Make your account' : joins ? 'Sign in to join' : again ? 'Sign in again' : 'Sign in'}</h1>
    {why !== undefined && !isNew ? <p className="ao-hint">{why}.</p> : again && !isNew ? <p className="ao-hint">Your session has ended. What you typed is kept here, and is saved after you sign in.</p> : null}
    {known.state === 'ready' && known.value.with.length > 0 && words.key === undefined ? <><div className="ao-ways">{known.value.with.map((way) => <Company key={way.name} way={way} invite={words.invite} again={again} />)}</div><p className="ao-or">or</p></> : null}
    {isNew && !linked ? <Labelled says="Key from your invitation or from the server"><input className="ao-input" value={key} required autoComplete="off" onChange={(event) => { setKey(event.currentTarget.value) }} /></Labelled> : null}
    <Labelled says="Email address"><input className="ao-input" type="email" required autoComplete="username" value={email} onChange={(event) => { setEmail(event.currentTarget.value) }} /></Labelled>
    {isNew ? <Labelled says="Your name"><input className="ao-input" required maxLength={300} autoComplete="name" value={name} onChange={(event) => { setName(event.currentTarget.value) }} /></Labelled> : null}
    <Labelled says={isNew ? `Password, at least ${shortest} characters` : 'Password'}><input className="ao-input" type="password" required minLength={isNew ? shortest : undefined} autoComplete={isNew ? 'new-password' : 'current-password'} value={password} onChange={(event) => { setPassword(event.currentTarget.value) }} /></Labelled>
    <Wrong failure={work.failure} />
    <button type="submit" className="ao-press" data-look="main" disabled={work.busy}>{isNew ? 'Make the account' : 'Sign in'}</button>
    <Press says={isNew ? 'I have an account already' : 'I have a key or an invitation'} onPress={() => { setNew(!isNew); work.clear() }} />
    {onTrial === undefined || linked ? null : <Press says="New here? Start a trial" onPress={onTrial} />}
  </form>
}
function Company({ way, invite, again }: { readonly way: Way; readonly invite: string | undefined; readonly again: boolean }): ReactNode {
  return <a className="ao-press" data-look="plain" href={`${way.address}?${new URLSearchParams({ next: hereAfterSignIn(), ...(invite === undefined ? {} : { invite }) }).toString()}`} target={again ? '_blank' : undefined} rel={again ? 'noopener' : undefined}>{way.title}</a>
}
export function ChooseOrganisation({ arrival: { organisations, closed } }: { readonly arrival: Arrival }): ReactNode {
  const { session } = useConnection(), work = useWork(), [name, setName] = useState(''), [another, setAnother] = useState(false), none = organisations.length === 0, names = none && (closed.length === 0 || another)
  const submit = (event: SubmitEvent<HTMLFormElement>): void => { event.preventDefault(); if (name.trim() !== '') work.run(() => session.found(name.trim())) }
  return <form className="ao-sign-in" onSubmit={submit}>
    <h1>{names ? 'Name your organisation' : none ? 'You cannot go in now' : 'Where do you want to work?'}</h1>
    {another ? null : closed.map((one) => <div key={one.id} className="ao-closed"><p>{one.says}.</p>{one.mayBringBack ? <Press says={`Bring ${one.name} back`} look={none ? 'main' : 'plain'} off={work.busy} onPress={() => { work.run(() => session.bringBack(one.id)) }} /> : null}</div>)}
    {none ? null : <div className="ao-choosing">{organisations.map((o) => <button key={o.id} type="button" className="ao-item" disabled={work.busy} onClick={() => { work.run(() => session.choose(o.id)) }}>{o.name}</button>)}</div>}
    {names ? <><p className="ao-hint">Files, people and sharing belong to an organisation. You will be its administrator.</p><Labelled says="Name of the organisation"><input className="ao-input" autoComplete="organization" value={name} maxLength={100} onChange={(event) => { setName(event.currentTarget.value) }} /></Labelled></> : null}
    <Wrong failure={work.failure} />
    {names ? <button type="submit" className="ao-press" data-look="main" disabled={work.busy || name.trim() === ''}>Continue</button> : null}
    {none && closed.length > 0 ? <Press says={another ? 'Back' : 'Make a new organisation'} onPress={() => { setAnother(!another); work.clear() }} /> : null}
    {closed.length > 0 && !another ? <Press says="Sign in again" off={work.busy} onPress={session.startOver} /> : null}
  </form>
}
