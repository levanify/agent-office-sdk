import { lazy, Suspense, type ReactNode } from 'react'
import { report } from '../connection/failure.ts'
import { useAddress } from '../hooks/use-address.ts'
import { useOffice, useStaysOpen } from '../hooks/use-office.ts'
import { OldPage } from './old-page.tsx'

export interface OfficeWorkspaceProps {
  readonly files?: boolean
  readonly ownApp?: boolean
  readonly boardFrames?: boolean
  readonly contactTables?: boolean
  readonly pdfPages?: boolean
}
const Inside = lazy(() => import('./entry.tsx').catch((error: unknown) => report(error, () => ({ default: OldPage }))))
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
        <Inside
          contactTables={contactTables === true}
          pdfPages={pdfPages === true}
          boardFrames={boardFrames === true}
          files={files !== false}
          ownApp={ownApp === true}
        />
      </Suspense>
    </div>
  )
}
