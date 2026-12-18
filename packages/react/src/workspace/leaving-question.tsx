import type { ReactNode } from 'react'
import { Press, Question } from '@office/draw/editor'
import { useConnection } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'

export function LeavingQuestion(): ReactNode {
  const { leaving, stay, leaveAnyway } = useConnection(), [first] = useStore(leaving)
  return first === undefined ? null : <Question title={`"${first.title}" is not saved`} onLeave={() => { stay(first.id) }} buttons={<>
    <Press says="Close without saving" look="plain" onPress={() => { leaveAnyway(first.id) }} />
    <Press says="Keep it open" look="main" onPress={() => { stay(first.id) }} />
  </>}><p>{first.why}.</p></Question>
}
