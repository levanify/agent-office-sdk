import type { ReactNode } from 'react'
import type { HasMargin } from '@office/draw'
import { Said } from '@office/draw/editor'
import type { WorkHost, WorkView } from '../connection/file-connection.ts'
import { useStore } from '../hooks/use-store.ts'

interface Told { readonly says: string; readonly kind: 'good' | 'warn' | 'bad' | undefined; readonly more: string }
const many = (n: number): string => n === 1 ? '1 change' : `${n} changes`
export function statusOf({ ended, line, waiting, unfinished, role }: Pick<WorkView<unknown>, 'ended' | 'line' | 'waiting' | 'unfinished' | 'role'>): Told {
  if (ended !== undefined) return { says: 'Closed', kind: 'bad', more: 'This file is not connected any more' }
  switch (line) {
    case 'offline': return { says: waiting === 0 ? 'Offline' : `Offline, ${many(waiting)} waiting to be saved`, kind: 'warn', more: 'What you change is kept in this tab, and is saved when the connection is back. Do not close the tab' }
    case 'maintenance': return { says: waiting === 0 ? 'Server is busy for a moment' : `${many(waiting)} waiting to be saved`, kind: 'warn', more: 'The server is being looked after. We keep trying' }
    case 'connecting': return { says: waiting === 0 ? 'Connecting' : `${many(waiting)} waiting to be saved`, kind: undefined, more: 'Getting the live connection' }
    case 'connected': return waiting > 0 ? { says: 'Saving', kind: undefined, more: `${many(waiting)} on the way to the server` } : unfinished > 0 ? { says: 'Not saved yet', kind: undefined, more: 'What you are typing is saved as soon as you finish it' } : role === 'viewer' ? { says: 'You can look', kind: undefined, more: 'You see every change as it happens, and cannot change this file' } : { says: 'Saved', kind: undefined, more: 'Everything is saved on the server' }
  }
}
export function FileStatus({ host }: { readonly host: WorkHost<HasMargin> }): ReactNode {
  const { says, kind, more } = statusOf(useStore(host))
  return <span className="ao-saved" role="status" title={more}>{kind === undefined ? says : <Said kind={kind}>{says}</Said>}</span>
}
