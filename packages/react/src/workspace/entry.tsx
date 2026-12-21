import type { ReactNode } from 'react'
import { Connection } from '../connection/connection.ts'
import { webDoor } from '../connection/door.ts'
import { ConnectionContext, useOffice } from '../hooks/use-office.ts'
import { Office } from '../connection/office.ts'
import { openersFor, withBoards } from './openers.ts'
import { Workspace, type WorkspaceProps } from './workspace.tsx'

export default function WorkspaceInside({
  boardFrames,
  ...props
}: WorkspaceProps & { readonly boardFrames: boolean }): ReactNode {
  const host = useOffice()
  const door = (office: Office) => webDoor(office.settings.server, office.token)
  const connection = boardFrames
    ? Connection.forWorkspace(
        Office.withBoards(host, (office) => new Connection(office, door(office), withBoards, ['board'])),
      )
    : Connection.forWorkspace(host.join((office) => new Connection(office, door(office), openersFor)))
  return (
    <ConnectionContext value={connection}>
      <Workspace {...props} />
    </ConnectionContext>
  )
}
