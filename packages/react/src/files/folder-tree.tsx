import { useState, type DragEvent, type KeyboardEvent, type ReactNode } from 'react'
import { Icon } from '@office/draw/editor'
import type { Entry } from '../connection/library.ts'
import { KindIcon } from '../controls/kind-icon.tsx'
import { Waiting } from '../controls/loads.tsx'
import { carriesItems, itemsCarried } from '../hooks/carrying.ts'
import { moveToBranch } from '../hooks/page.ts'
import { useConnection, useMe, useOffice, useOfficeView } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'

export type DropItems = (ids: readonly string[], into: Entry, workspace: string) => void
interface Branch { readonly entry: Entry; readonly workspace: string; readonly onPath: readonly string[]; readonly onDropItems: DropItems }

export function FolderBranch({ entry, workspace, onPath, onDropItems }: Branch): ReactNode {
  const [chosen, setOpen] = useState<boolean | undefined>(undefined), open = chosen ?? onPath.includes(entry.id), [over, setOver] = useState(false), office = useOffice(), { screen } = useOfficeView(), me = useMe()
  const here = screen.at === 'files' && screen.folder === entry.id
  const press = (event: KeyboardEvent<HTMLElement>): void => {
    switch (event.key) {
      case 'ArrowDown': case 'ArrowUp': event.preventDefault(); moveToBranch(event.currentTarget, event.key === 'ArrowDown' ? 1 : -1); break
      case 'ArrowRight': case 'ArrowLeft': event.preventDefault(); setOpen(event.key === 'ArrowRight'); break
    }
  }
  const dragOver = (event: DragEvent): void => { if (carriesItems(event)) { event.preventDefault(); setOver(true) } }
  const drop = (event: DragEvent): void => { setOver(false); const ids = itemsCarried(event); if (ids.length > 0) { event.preventDefault(); onDropItems(ids, entry, workspace) } }
  return <li>
    <div className="ao-branch" data-here={here ? 'yes' : undefined} data-over={over ? 'yes' : undefined} onDragOver={dragOver} onDragLeave={() => { setOver(false) }} onDrop={drop}>
      <button type="button" className="ao-fold" tabIndex={-1} data-open={open ? 'yes' : undefined} aria-expanded={open} aria-label={`${open ? 'Close' : 'Open'} ${entry.title}`} onClick={() => { setOpen(!open) }}><Icon name="right" /></button>
      <button type="button" className="ao-branch-name" tabIndex={here || entry.kind === 'workspace' ? 0 : -1} aria-expanded={open} onKeyDown={press} aria-current={here ? 'page' : undefined} onClick={() => { setOpen(true); office.show({ at: 'files', folder: entry.id }) }}><KindIcon kind={entry.id === me?.myFiles ? 'folder' : entry.kind} /><span>{entry.title}</span></button>
    </div>
    {open ? <Inside id={entry.id} workspace={workspace} onPath={onPath} onDropItems={onDropItems} /> : null}
  </li>
}
function Inside({ id, workspace, onPath, onDropItems }: { readonly id: string; readonly workspace: string; readonly onPath: readonly string[]; readonly onDropItems: DropItems }): ReactNode {
  const now = useStore(useConnection().library.inside.of(id))
  if (now.state === 'loading') return <Waiting says="Getting the folders" lines={2} />
  if (now.state === 'failed') return <p className="ao-hint">{now.failure.message}</p>
  const folders = now.value.entries.filter((entry) => entry.kind === 'folder')
  return folders.length === 0 ? null : <ul className="ao-tree">{folders.map((entry) => <FolderBranch key={entry.id} entry={entry} workspace={workspace} onPath={onPath} onDropItems={onDropItems} />)}</ul>
}
