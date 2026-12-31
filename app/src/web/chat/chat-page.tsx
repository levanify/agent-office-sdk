import { Effect } from 'effect'
import { asked, answered, notDone, type Asked } from '@office/draw/editor/effect'
import { StrictMode, type ReactNode } from 'react'
import { OfficeProvider, OfficeWorkspace } from '@office/react'
import { Chat } from './chat.tsx'

export function signedIn(): Asked<string> {
  return Effect.gen(function* () {
    const answer = yield* asked(() => fetch('/office-token', { method: 'POST' }))
    if (!answer.ok) return yield* notDone('Sign in again')
    const token = yield* asked(() => answer.text())
    if (token.trim() === '') return yield* notDone('Sign in again')
    return token
  })
}
const signIn = (): Promise<string> => answered(signedIn())
export function ChatPage({
  token,
  server,
  model,
}: {
  readonly token: string
  readonly server: string
  readonly model: string | undefined
}): ReactNode {
  return (
    <StrictMode>
      <OfficeProvider token={token} server={server} signIn={signIn}>
        <div className="beside">
          <Chat model={model} />
          <OfficeWorkspace pdfPages files={model !== undefined} />
        </div>
      </OfficeProvider>
    </StrictMode>
  )
}
