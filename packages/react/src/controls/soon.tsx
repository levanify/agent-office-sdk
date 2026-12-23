import type { ReactNode } from 'react'
import { Press, Question } from '@office/draw/editor'
import { Waiting } from './loads.tsx'

export function Soon({ onLeave }: { readonly onLeave: () => void }): ReactNode {
  return (
    <Question title="One moment" onLeave={onLeave} buttons={<Press says="Cancel" look="plain" onPress={onLeave} />}>
      <Waiting says="Getting this question" lines={3} />
    </Question>
  )
}
