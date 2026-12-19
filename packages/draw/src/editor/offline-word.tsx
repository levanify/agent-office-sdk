import type { ReactNode } from 'react'
import type { FileView } from '@office/core'
import { Icon } from './icon.tsx'

export const isOffline = ({ line }: Pick<FileView<unknown>, 'line'>): boolean => line === 'offline' || line === 'maintenance'
export function OfflineWord({ waiting }: { readonly waiting: number }): ReactNode {
  return <span className="ao-status-word" data-kind="warn"><Icon name="warning" />Offline. {waiting === 0 ? 'Nothing is waiting to be saved' : waiting === 1 ? '1 change is waiting to be saved' : `${new Intl.NumberFormat('en').format(waiting)} changes are waiting to be saved`}</span>
}
