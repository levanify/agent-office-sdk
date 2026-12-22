import { useState, type ReactNode } from 'react'
import type { RecoveryPolicy } from '../connection/recovery-policy.ts'
import { encryptedEdits } from '../hooks/encrypted-edits.ts'
import { Office } from '../connection/office.ts'
import { OfficeContext } from '../hooks/use-office.ts'

export interface OfficeProviderProps {
  readonly recoverEdits?: RecoveryPolicy
  readonly server: string
  readonly token?: string
  readonly signIn?: () => Promise<string>
  readonly children: ReactNode
}
export function OfficeProvider({ server, token, signIn, recoverEdits, children }: OfficeProviderProps): ReactNode {
  const [office] = useState(
    () =>
      new Office({
        server,
        token,
        signIn,
        openStore: recoverEdits === undefined ? undefined : encryptedEdits(recoverEdits),
      }),
  )
  return <OfficeContext value={office}>{children}</OfficeContext>
}
