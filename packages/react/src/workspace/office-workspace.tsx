import { lazy, Suspense, type ReactNode } from 'react'
import { later } from '../controls/later.tsx'
import { useAddress } from '../hooks/use-address.ts'
import { useOffice, useStaysOpen } from '../hooks/use-office.ts'

export interface OfficeWorkspaceProps {
  readonly files?: boolean
  readonly ownApp?: boolean
  readonly boardFrames?: boolean
  readonly contactTables?: boolean
  readonly pdfPages?: boolean
}
const Embedded = lazy(() => later(() => import('./entry.tsx').then((its) => its.WorkspaceInside)))
const OwnApp = lazy(() => later(() => import('./own-app.tsx').then((its) => its.OwnApp)))
export function OfficeWorkspace({
  files,
  ownApp,
  boardFrames,
  contactTables,
  pdfPages,
}: OfficeWorkspaceProps): ReactNode {
  const office = useOffice()
  useStaysOpen(office)
  useAddress(office, ownApp === true)
  const shown = {
    files: files !== false,
    boardFrames: boardFrames === true,
    contactTables: contactTables === true,
    pdfPages: pdfPages === true,
  }
  return (
    <div className="ao ao-office">
      <Suspense
        fallback={
          <div className="ao-waiting" role="status" aria-label="Getting the workspace">
            <i />
            <i />
            <i />
          </div>
        }
      >
        {ownApp === true ? <OwnApp {...shown} /> : <Embedded {...shown} signIn={undefined} />}
      </Suspense>
    </div>
  )
}
