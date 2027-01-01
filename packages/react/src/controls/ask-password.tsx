import { useId, useState, type ReactNode, type SubmitEvent } from 'react'
import { Labelled, Press, Question } from '@office/draw/editor'
import { chooseAll } from '../hooks/page.ts'
import { useWork } from '../hooks/use-work.ts'
import { Wrong } from './loads.tsx'
import { type Work } from '../connection/page-runner.ts'

interface Asking {
  readonly title: string
  readonly go: string
  readonly twice?: boolean
  readonly children: ReactNode
  readonly onPassword: (password: string) => Work
  readonly onLeave: () => void
}
const longest = 255
export function AskPassword({ title, go, twice = false, children, onPassword, onLeave }: Asking): ReactNode {
  const [password, setPassword] = useState(''),
    [again, setAgain] = useState(''),
    work = useWork(),
    form = useId(),
    differ = twice && again !== '' && again !== password,
    ready = password !== '' && (!twice || again === password)
  const submit = (event: SubmitEvent<HTMLFormElement>): void => {
    event.preventDefault()
    if (ready) work.run(onPassword(password))
  }
  return (
    <Question
      title={title}
      onLeave={onLeave}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={onLeave} />
          <button type="submit" form={form} className="ao-press" data-look="main" disabled={work.busy || !ready}>
            {go}
          </button>
        </>
      }
    >
      <form id={form} className="ao-pile" onSubmit={submit}>
        {children}
        <Labelled says="Password">
          <input
            ref={chooseAll}
            className="ao-input"
            type="password"
            autoComplete={twice ? 'new-password' : 'off'}
            value={password}
            maxLength={longest}
            onChange={(event) => {
              setPassword(event.currentTarget.value)
            }}
          />
        </Labelled>
        {twice ? (
          <Labelled says="The same password again">
            <input
              className="ao-input"
              type="password"
              autoComplete="new-password"
              value={again}
              maxLength={longest}
              onChange={(event) => {
                setAgain(event.currentTarget.value)
              }}
            />
          </Labelled>
        ) : null}
        {differ ? (
          <p className="ao-hint" role="alert">
            The two passwords are not the same
          </p>
        ) : null}
        <Wrong failure={work.failure} />
      </form>
    </Question>
  )
}
