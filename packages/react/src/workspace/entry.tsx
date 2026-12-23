import type { Extension } from '../connection/library.ts'
import type { ReactNode } from 'react'
import { Connection } from '../connection/connection.ts'
import { webDoor } from '../connection/door.ts'
import { ConnectionContext, useOffice } from '../hooks/use-office.ts'
import { Office } from '../connection/office.ts'
import { openersFor, withExtensions } from './openers.ts'
import { Workspace, type WorkspaceProps } from './workspace.tsx'

export interface EntryProps extends WorkspaceProps {
  readonly boardFrames: boolean
  readonly contactTables: boolean
  readonly pdfPages: boolean
}
export function WorkspaceInside({ boardFrames, contactTables, pdfPages, ...props }: EntryProps): ReactNode {
  const host = useOffice()
  const door = (office: Office) => webDoor(office.settings.server, office.token, office.settings.signIn === undefined)
  const additional: Extension[] = []
  if (boardFrames) additional.push('board')
  if (contactTables) additional.push('records')
  if (pdfPages) additional.push('pdf')
  const connection =
    additional.length > 0
      ? Connection.forWorkspace(
          Office.withExtensions(host, (office) => new Connection(office, door(office), withExtensions, additional)),
        )
      : Connection.forWorkspace(host.join((office) => new Connection(office, door(office), openersFor)))
  return (
    <ConnectionContext value={connection}>
      <Workspace {...props} />
    </ConnectionContext>
  )
}
