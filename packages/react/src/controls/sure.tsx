import { Effect } from 'effect'
import type { ReactNode } from 'react'
import { Press, Question } from '@office/draw/editor'
import { useWork } from '../hooks/use-work.ts'
import { Wrong } from './loads.tsx'
import { type Work } from '../connection/page-runner.ts'

interface Asking {
  readonly title: string
  readonly go: string
  readonly danger?: boolean
  readonly children?: ReactNode
  readonly onYes: Work
  readonly onLeave: () => void
}
export function Sure({ title, go, danger, children, onYes, onLeave }: Asking): ReactNode {
  const work = useWork()
  return (
    <Question
      title={title}
      onLeave={onLeave}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={onLeave} />
          <Press
            says={go}
            look={danger === true ? 'danger' : 'main'}
            off={work.busy}
            onPress={() => {
              work.run(Effect.map(onYes, onLeave))
            }}
          />
        </>
      }
    >
      {children}
      <Wrong failure={work.failure} />
    </Question>
  )
}
