import { useState, type ReactNode } from 'react'
import type { HasMargin } from '@office/draw'
import { Press, Question } from '@office/draw/editor'
import type { WorkHost } from '../connection/file-connection.ts'
import { useStore } from '../hooks/use-store.ts'

export function LostQuestion({ host }: { readonly host: WorkHost<HasMargin> }): ReactNode {
  const { toAsk: lost } = useStore(host), [first] = lost, [wrong, setWrong] = useState<string | undefined>(undefined)
  if (first === undefined) return null
  const leave = (): void => { setWrong(undefined); host.forget(String(first.turn)) }
  return <Question key={first.turn} title="This was not saved" onLeave={leave} buttons={<><Press says="Leave it out" look="plain" onPress={leave} /><Press says="Type it again" look="main" onPress={() => { setWrong(host.typeAgain(first)?.refusal.message) }} /></>}>
    <p>{first.says}</p>
    <p className="ao-hint">{wrong ?? first.message}</p>
    {lost.length > 1 ? <p className="ao-hint">{lost.length - 1} more after this one</p> : null}
  </Question>
}
