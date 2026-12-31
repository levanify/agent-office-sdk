import { Effect } from 'effect'
import { useId, useState, type ReactNode, type SubmitEvent } from 'react'
import { Labelled, Press, Question } from '@office/draw/editor'
import { chooseAll } from '../hooks/page.ts'
import { useWork } from '../hooks/use-work.ts'
import { Wrong } from './loads.tsx'
import { type Work } from '../connection/page-runner.ts'

interface Asking {
  readonly title: string
  readonly label: string
  readonly initialName: string
  readonly go: string
  readonly most?: number
  readonly about?: string | undefined
  readonly children?: ReactNode
  readonly onName: (name: string) => Work
  readonly onLeave: () => void
}
export function AskName({ title, label, initialName, go, most, about, children, onName, onLeave }: Asking): ReactNode {
  const [name, setName] = useState(initialName),
    work = useWork(),
    form = useId(),
    told = useId(),
    ready = name.trim() !== ''
  const submit = (event: SubmitEvent<HTMLFormElement>): void => {
    event.preventDefault()
    if (ready) work.run(Effect.map(onName(name.trim()), onLeave))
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
        <Labelled says={label}>
          <input
            ref={chooseAll}
            className="ao-input"
            aria-describedby={about === undefined ? undefined : told}
            value={name}
            maxLength={most ?? 255}
            onChange={(event) => {
              setName(event.currentTarget.value)
            }}
          />
        </Labelled>
        {about === undefined ? null : (
          <p id={told} className="ao-hint">
            {about}
          </p>
        )}
        {children}
        <Wrong failure={work.failure} />
      </form>
    </Question>
  )
}
