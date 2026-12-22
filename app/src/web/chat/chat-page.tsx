import { StrictMode, type ReactNode } from 'react'
import { OfficeProvider, OfficeWorkspace } from '@office/react'
import { Chat } from './chat.tsx'

export async function signIn(): Promise<string> {
  const answer = await fetch('/office-token', { method: 'POST' })
  if (!answer.ok) throw new Error('Sign in again')
  const token = await answer.text()
  if (token.trim() === '') throw new Error('Sign in again')
  return token
}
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
          <OfficeWorkspace boardFrames contactTables pdfPages files={model !== undefined} />
        </div>
      </OfficeProvider>
    </StrictMode>
  )
}
