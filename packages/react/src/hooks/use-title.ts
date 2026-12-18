import { useSyncExternalStore } from 'react'
import { useConnection } from './use-office.ts'
import { usePart, useStore } from './use-store.ts'
import type { WorkHost, WorkView } from '../connection/file-connection.ts'

const never = (): (() => void) => () => undefined
export interface Titled { readonly title: string; readonly kind: WorkView<unknown>['kind'] | undefined; readonly waiting: number }
export function useTitle(id: string): Titled {
  const connection = useConnection(), now = useStore(connection.file(id)), host: WorkHost<unknown> | undefined = now.state === 'open' ? now.opened.host : undefined
  const view = useSyncExternalStore(host?.subscribe ?? never, () => host?.view()), known = usePart(connection.library.known, (all) => all.get(id)), kind = known?.kind
  return { title: known?.title ?? view?.title ?? (now.state === 'failed' ? 'Not opened' : 'Opening'), kind: view?.kind ?? (kind === 'folder' || kind === 'workspace' ? undefined : kind), waiting: view?.waiting ?? 0 }
}
