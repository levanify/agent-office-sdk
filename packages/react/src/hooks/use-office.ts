import type { Extension } from '../connection/library.ts'
import { createContext, use, useSyncExternalStore } from 'react'
import type { Connection } from '../connection/connection.ts'
import type { Office, OfficeView } from '../connection/office.ts'
import type { Me } from '../connection/person-pages.ts'

export const OfficeContext = createContext<Office | undefined>(undefined)
type Workspace =
  ReturnType<typeof Connection.forWorkspace<never>> | ReturnType<typeof Connection.forWorkspace<Extension>>
export const ConnectionContext = createContext<Workspace | undefined>(undefined)

export function useOffice(): Office {
  const office = use(OfficeContext)
  if (office === undefined) throw new Error('Put this inside an OfficeProvider')
  return office
}
export function useConnection(): Workspace {
  const connection = use(ConnectionContext)
  if (connection === undefined) throw new Error('This is a part of the OfficeWorkspace')
  return connection
}
export function useOfficeView(): OfficeView {
  const office = useOffice()
  return useSyncExternalStore(office.subscribe, office.view)
}
export const useStaysOpen = (office: Office): void => {
  useSyncExternalStore(office.wake, () => undefined)
}
export function useMe(): Me | undefined {
  const { session } = useConnection()
  return useSyncExternalStore(session.subscribe, () => session.me)
}
