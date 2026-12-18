import type { ReactNode } from 'react'
import { Connection } from '../connection/connection.ts'
import { webDoor } from '../connection/door.ts'
import { ConnectionContext, useOffice } from '../hooks/use-office.ts'
import { openersFor } from './openers.tsx'
import { Workspace, type WorkspaceProps } from './workspace.tsx'

export default function WorkspaceInside(props: WorkspaceProps): ReactNode {
  const connection = useOffice().join((office) => {
    const door = webDoor(office.settings.server, office.token)
    return new Connection(office, door, openersFor)
  })
  return <ConnectionContext value={connection}><Workspace {...props} /></ConnectionContext>
}
