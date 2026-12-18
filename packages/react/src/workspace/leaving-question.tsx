import type { ReactNode } from 'react'
import { Press, Question } from '@office/draw/editor'
import { keysToFile } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'

export function LeavingQuestion(): ReactNode {
  const { leaving, stay, leaveAnyway } = useConnection(), [first] = useStore(leaving)
  if (first === undefined) return null
  const keep = (): void => { stay(first.id); keysToFile() }
  return <Question title={`"${first.title}" is not saved`} onLeave={keep} buttons={<>
    <Press says="Close without saving" look="plain" onPress={() => { leaveAnyway(first.id) }} />
    <Press says="Keep it open" look="main" onPress={keep} />
  </>}><p>{first.why}.</p></Question>
}
