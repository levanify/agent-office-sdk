import type { ReactNode } from 'react'
import { Question } from '@office/draw/editor'
import { Waiting } from './loads.tsx'

export function Soon({ onLeave }: { readonly onLeave: () => void }): ReactNode {
  return (
    <Question title="One moment" onLeave={onLeave} buttons={null}>
      <Waiting says="Getting this question" lines={3} />
    </Question>
  )
}
