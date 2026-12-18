import { StrictMode, type ReactNode } from 'react'
import { OfficeProvider, OfficeWorkspace } from '@office/react'
import { Chat } from './chat.tsx'

async function signIn(): Promise<string> {
  const answer = await fetch('/office-token', { method: 'POST' })
  if (!answer.ok) throw new Error('Sign in again')
  return answer.text()
}
export function ChatPage({ server }: { readonly server: string }): ReactNode {
  return <StrictMode>
    <OfficeProvider server={server} signIn={signIn}>
      <div className="beside"><Chat /><OfficeWorkspace files={false} /></div>
    </OfficeProvider>
  </StrictMode>
}
