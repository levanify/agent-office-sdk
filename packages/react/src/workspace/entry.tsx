import type { ReactNode } from 'react'
import { Connection } from '../connection/connection.ts'
import { webDoor } from '../connection/door.ts'
import { ConnectionContext, useOffice } from '../hooks/use-office.ts'
import { Office } from '../connection/office.ts'
import { publishedConnection } from '../connection/published-connection.ts'
import { openersFor, withExtensions } from './openers.ts'
import { Workspace, type WorkspaceProps } from './workspace.tsx'

export interface EntryProps extends WorkspaceProps {
  readonly pdfPages: boolean
}
export function WorkspaceInside({ pdfPages, ...props }: EntryProps): ReactNode {
  const host = useOffice()
  const door = (office: Office) => webDoor(office.settings.server, office.token, office.settings.signIn === undefined)
  const connection = pdfPages
    ? Connection.forWorkspace(
        Office.withExtensions(host, (office) => new Connection(office, door(office), withExtensions, ['pdf'])),
      )
    : Connection.forWorkspace(
        Office.connected(host, (office) => new Connection(office, door(office), openersFor), publishedConnection),
      )
  return (
    <ConnectionContext value={connection}>
      <Workspace {...props} />
    </ConnectionContext>
  )
}
