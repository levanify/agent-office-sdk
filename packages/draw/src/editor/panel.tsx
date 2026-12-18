import type { ReactNode } from 'react'
import { IconPress } from './press.tsx'

export function Panel({ title, onClose, children }: { readonly title: string; readonly onClose: () => void; readonly children: ReactNode }): ReactNode {
  return <aside className="ao-panel" aria-label={title}><div className="ao-panel-head">{title}<IconPress says="Close" icon="close" onPress={onClose} /></div>{children}</aside>
}
