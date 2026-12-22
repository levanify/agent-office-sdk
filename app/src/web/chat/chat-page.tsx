import { StrictMode, type ReactNode } from 'react'
import { OfficeProvider, OfficeWorkspace } from '@office/react'
import { Chat } from './chat.tsx'

async function signIn(): Promise<string> {
  const answer = await fetch('/office-token', { method: 'POST' })
  if (!answer.ok) throw new Error('Sign in again')
  return answer.text()
}
export function ChatPage({
  server,
  model,
}: {
  readonly server: string
  readonly model: string | undefined
}): ReactNode {
  return (
    <StrictMode>
      <OfficeProvider server={server} signIn={signIn}>
        <div className="beside">
          <Chat model={model} />
          <OfficeWorkspace boardFrames contactTables pdfPages files={model !== undefined} />
        </div>
      </OfficeProvider>
    </StrictMode>
  )
}
