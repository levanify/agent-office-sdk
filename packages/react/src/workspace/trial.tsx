import { useState, type ReactNode, type SubmitEvent } from 'react'
import { Icon, Labelled, Press } from '@office/draw/editor'
import { Wrong } from '../controls/loads.tsx'
import { forgetArrivalWords } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

const Brand = (): ReactNode => <p className="ao-brand"><Icon name="sheet" />Agent Office</p>
export function AskForTrial({ days, onLeave }: { readonly days: number; readonly onLeave: () => void }): ReactNode {
  const { pages } = useConnection(), work = useWork(), [email, setEmail] = useState(''), [name, setName] = useState(''), [password, setPassword] = useState(''), [organisation, setOrganisation] = useState(''), [sentTo, setSentTo] = useState<string | undefined>(undefined)
  const submit = (event: SubmitEvent<HTMLFormElement>): void => {
    event.preventDefault()
    const wants = { email: email.trim(), name: name.trim(), password, organisation: organisation.trim() }
    work.run(async () => { await pages.askForTrial(wants); setSentTo(wants.email) })
  }
  if (sentTo !== undefined) return <div className="ao-sign-in" role="status">
    <Brand />
    <h1>Look at your email</h1>
    <p className="ao-hint">We have sent an email to {sentTo}. Open the link in it, and your office is ready. The link works once, for one day.</p>
    <p className="ao-hint">Nothing there after a few minutes? Look in your spam folder. You can ask for another one after 10 minutes.</p>
    <Press says="Back" onPress={onLeave} />
  </div>
  return <form className="ao-sign-in" onSubmit={submit}>
    <Brand />
    <h1>Start a trial</h1>
    <p className="ao-hint">{days} days with everything in it, and without a payment card.</p>
    <Labelled says="Email address"><input className="ao-input" type="email" required autoComplete="username" maxLength={300} value={email} onChange={(event) => { setEmail(event.currentTarget.value) }} /></Labelled>
    <Labelled says="Your name"><input className="ao-input" required maxLength={300} autoComplete="name" value={name} onChange={(event) => { setName(event.currentTarget.value) }} /></Labelled>
    <Labelled says="Password, at least 12 characters"><input className="ao-input" type="password" required minLength={12} maxLength={300} autoComplete="new-password" value={password} onChange={(event) => { setPassword(event.currentTarget.value) }} /></Labelled>
    <Labelled says="Name of your organisation"><input className="ao-input" required maxLength={100} autoComplete="organization" value={organisation} onChange={(event) => { setOrganisation(event.currentTarget.value) }} /></Labelled>
    <Wrong failure={work.failure} />
    <button type="submit" className="ao-press" data-look="main" disabled={work.busy}>Send me the link</button>
    <Press says="I have an account already" onPress={onLeave} />
  </form>
}
export function OpenTrial({ word, onLeave }: { readonly word: string; readonly onLeave: () => void }): ReactNode {
  const { session } = useConnection(), work = useWork()
  return <div className="ao-sign-in">
    <Brand />
    <h1>{work.failure === undefined ? 'Your office is ready' : 'We could not open your office'}</h1>
    {work.failure === undefined ? <p className="ao-hint">Open it here, and make your first file. The password is the one you chose.</p> : null}
    <Wrong failure={work.failure} />
    {work.failure === undefined ? <Press says="Open my office" look="main" off={work.busy} onPress={() => { work.run(async () => { await session.openTrial(word); forgetArrivalWords() }) }} /> : <Press says="Go to the beginning" look="main" onPress={() => { forgetArrivalWords(); onLeave() }} />}
  </div>
}
