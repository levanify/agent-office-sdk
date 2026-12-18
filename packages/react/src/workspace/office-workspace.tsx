import { lazy, Suspense, type ReactNode } from 'react'
import { useAddress } from '../hooks/use-address.ts'
import { useOffice, useStaysOpen } from '../hooks/use-office.ts'

export interface OfficeWorkspaceProps { readonly files?: boolean; readonly ownApp?: boolean }
const Inside = lazy(() => import('./entry.tsx'))
export function OfficeWorkspace({ files, ownApp }: OfficeWorkspaceProps): ReactNode {
  const office = useOffice()
  useStaysOpen(office)
  useAddress(office, ownApp === true)
  return <div className="ao ao-office"><Suspense fallback={<div className="ao-waiting" role="status" aria-label="Getting the workspace"><i /><i /><i /></div>}><Inside files={files !== false} ownApp={ownApp === true} /></Suspense></div>
}
