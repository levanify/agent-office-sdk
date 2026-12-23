import { StrictMode, type ReactNode } from 'react'
import { OfficeProvider, OfficeWorkspace } from '@office/react'

export function OurApp({ server }: { readonly server: string }): ReactNode {
  return (
    <StrictMode>
      <OfficeProvider server={server}>
        <OfficeWorkspace boardFrames contactTables pdfPages ownApp />
      </OfficeProvider>
    </StrictMode>
  )
}
