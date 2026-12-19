import type { ReactNode } from 'react'
import { IconPress, Menu, type MenuItem } from '@office/draw/editor'
import { KindIcon } from '../controls/kind-icon.tsx'
import { letGoOfKeys } from '../hooks/page.ts'
import { useOffice, useOfficeView } from '../hooks/use-office.ts'
import { useTitle } from '../hooks/use-title.ts'

export function TabStrip({ rail, onRail, places }: { readonly rail: boolean | undefined; readonly onRail: () => void; readonly places: readonly MenuItem[] }): ReactNode {
  const { tabs, screen, marked } = useOfficeView()
  return <div className="ao-open-tabs">
    <span className="ao-rail-toggle"><IconPress says={rail === false ? 'Show folders' : 'Hide folders'} icon="menu" onPress={onRail} /></span>
    <span className="ao-narrow-places"><Menu says="Files and settings" icon="menu" items={places} /></span>
    <nav className="ao-open-list" aria-label="Open files">{tabs.map((id) => <Tab key={id} id={id} here={screen.at === 'file' && screen.id === id} marked={marked.has(id)} />)}</nav>
  </div>
}
function Tab({ id, here, marked }: { readonly id: string; readonly here: boolean; readonly marked: boolean }): ReactNode {
  const office = useOffice(), { title, kind, waiting } = useTitle(id)
  return <div className="ao-open-tab" data-here={here ? 'yes' : undefined} onAuxClick={(event) => { if (event.button === 1) { event.preventDefault(); office.close(id) } }}>
    <button type="button" className="ao-open-name" aria-current={here ? 'page' : undefined} title={title} onClick={(event) => { letGoOfKeys(event); office.open(id) }}>{kind === undefined ? <span className="ao-kind" /> : <KindIcon kind={kind} />}<span>{title}</span>{marked && kind !== undefined ? <i className="ao-mark" role="img" aria-label="Changed since you looked" /> : null}</button>
    <button type="button" className="ao-open-close" aria-label={waiting > 0 ? `Close ${title}, after it is saved` : `Close ${title}`} title="Close" onClick={() => { office.close(id) }}>×</button>
  </div>
}
