import { useState, type KeyboardEvent, type ReactNode } from 'react'
import { Icon, IconPress, Menu, usePart, usePartOfFile } from '@office/draw/editor'
import { run } from './commands.ts'
import type { Open } from './panel-fields.tsx'

const many = (count: number, one: string, more: string): string => `${new Intl.NumberFormat('en').format(count)} ${count === 1 ? one : more}`
function Mode({ view }: Open): ReactNode {
  const notice = usePart(view.followers, 'state', () => view.notice), connected = usePartOfFile(view.host, (v) => v.connected), sending = usePartOfFile(view.host, (v) => v.waiting), draft = usePart(view.followers, 'state', () => view.writing.writer.draft !== undefined)
  if (notice !== undefined) return <span className="ao-status-word ao-notice" role="status">{notice}</span>
  if (!connected) return <span className="ao-status-word" data-kind="warn"><Icon name="warning" />Offline. {sending === 0 ? 'Nothing is waiting to be saved' : `${many(sending, 'change is', 'changes are')} waiting to be saved`}</span>
  return <span className="ao-status-word">{sending > 0 || draft ? 'Saving' : 'Ready'}</span>
}
function PageNumber({ view }: Open): ReactNode {
  const now = usePart(view.followers, 'frame', () => view.pageNow + 1), count = usePart(view.followers, 'frame', () => view.pageCount), done = usePart(view.followers, 'frame', () => view.laidOut), [typed, setTyped] = useState<string>()
  const go = (): void => { const page = Number(typed); setTyped(undefined); if (Number.isInteger(page) && page > 0) { view.goToPage(page); view.takeKeys() } }
  const keys = (event: KeyboardEvent<HTMLInputElement>): void => { if (event.key === 'Enter') { event.preventDefault(); go() } else if (event.key === 'Escape') { setTyped(undefined); view.takeKeys() } }
  return <label className="ao-page-number">Page <input className="ao-input" aria-label="Go to page" inputMode="numeric" value={typed ?? String(now)} onFocus={(event) => { event.currentTarget.select() }} onChange={(event) => { setTyped(event.currentTarget.value) }} onKeyDown={keys} onBlur={() => { setTyped(undefined) }} /> of {count}{done ? '' : ', counting'}</label>
}
const steps = [0.5, 0.75, 1, 1.25, 1.5, 2, 3] as const
export function StatusLine({ view }: Open): ReactNode {
  const zoom = usePart(view.followers, 'frame', () => Math.round(view.zoom * 100)), old = usePartOfFile(view.host, (v) => v.reader.margin.links.filter((l) => l.state === 'changed').length)
  return <div className="ao-status"><Mode view={view} />
    {old > 0 ? <button type="button" className="ao-status-word" data-kind="warn" onClick={() => { if (view.panel !== 'links') view.openPanel('links') }}><Icon name="warning" />{many(old, 'linked number has', 'linked numbers have')} changed</button> : null}
    <PageNumber view={view} />
    <div className="ao-zoom"><IconPress says="Zoom out" icon="minus" onPress={() => { run(view, 'zoomOut') }} /><Menu says="Zoom" shown={`${zoom}%`} items={[{ says: 'Fit the width', onPress: () => { view.setZoom('width') } }, { says: 'Fit the page', onPress: () => { view.setZoom('page') } }, ...steps.map((step, i) => ({ says: `${Math.round(step * 100)}%`, on: Math.abs(step * 100 - zoom) < 0.5, lineAbove: i === 0, onPress: () => { view.setZoom(step) } }))]} /><IconPress says="Zoom in" icon="plus" onPress={() => { run(view, 'zoomIn') }} /></div>
  </div>
}
