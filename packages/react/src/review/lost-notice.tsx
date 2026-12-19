import { useState, type ReactNode } from 'react'
import type { HasMargin } from '@office/draw'
import { Press } from '@office/draw/editor'
import type { WorkHost } from '../connection/file-connection.ts'
import { useStore } from '../hooks/use-store.ts'
import { plainWords } from './plain-words.ts'

export function LostNotice({ host }: { readonly host: WorkHost<HasMargin> }): ReactNode {
  const { toAsk: lost, role } = useStore(host), [first] = lost, [wrong, setWrong] = useState<string | undefined>(undefined)
  if (first === undefined) return null
  const leave = (): void => { setWrong(undefined); host.forget(String(first.turn)) }
  return <div className="ao-notices ao-lost" role="alert" aria-label="This was not saved">
    <p><b>This was not saved: {first.says}.</b> {plainWords(wrong ?? first.message)}{lost.length > 1 ? `. ${lost.length - 1} more after this one` : ''}</p>
    <span className="ao-lost-buttons"><Press says="Leave it out" look="plain" onPress={leave} />{role === 'viewer' ? null : <Press says="Type it again" look="main" onPress={() => { setWrong(host.typeAgain(first)?.refusal.message) }} />}</span>
  </div>
}
