import { useState, type ReactNode } from 'react'
import { Office } from '../connection/office.ts'
import { OfficeContext } from '../hooks/use-office.ts'

export interface OfficeProviderProps { readonly server: string; readonly token?: string; readonly signIn?: () => Promise<string>; readonly children: ReactNode }
export function OfficeProvider({ server, token, signIn, children }: OfficeProviderProps): ReactNode {
  const [office] = useState(() => new Office({ server, token, signIn }))
  return <OfficeContext value={office}>{children}</OfficeContext>
}
