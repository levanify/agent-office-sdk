import type { ReactNode } from 'react'
import type { HasMargin } from '@office/draw'
import { IconPress, Panel, Press } from '@office/draw/editor'
import type { CitedPage, WorkHost } from '../connection/file-connection.ts'
import { Loads } from '../controls/loads.tsx'
import { openBeside, showsFile } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'

export function SourcesPanel({ host, place, onClose }: { readonly host: WorkHost<HasMargin>; readonly place: string | undefined; readonly onClose: () => void }): ReactNode {
  const { sources, addressOf } = useStore(host), all = sources.map((source) => ({ ...source, address: addressOf(source.at) })), here = all.filter((source) => source.address !== undefined && source.address === place), rest = all.filter((source) => !here.includes(source))
  return <Panel title="Sources" onClose={onClose}>{[{ title: place === undefined ? '' : `For ${place}`, list: here }, { title: here.length === 0 ? '' : 'Elsewhere in this file', list: rest }].map(({ title, list }) => list.length === 0 ? null : <div key={title} className="ao-panel-part">
    {title === '' ? null : <h3 className="ao-hint">{title}</h3>}
    <ul className="ao-sources">{list.map(({ id, at, address, quote, note, upload, page, web, by }) => <li key={id}>
      <button type="button" className="ao-place" disabled={address === undefined} onClick={() => { host.goTo(at) }}>{address ?? 'Its place is gone'}</button>
      {quote === undefined ? null : <q>{quote}</q>}{note === undefined ? null : <p>{note}</p>}
      {upload === undefined ? null : <Press says={page === undefined ? 'Open the source' : `Open page ${page}`} icon="source" look="plain" onPress={() => { host.showSource({ id: upload, page }) }} />}
      {web === undefined ? null : <a href={web} target="_blank" rel="noreferrer">{web}</a>}
      <small>{by}</small>
    </li>)}</ul>
  </div>)}</Panel>
}

export function SourceShown({ source, onClose }: { readonly source: CitedPage; readonly onClose: () => void }): ReactNode {
  const { sources } = useConnection(), { id, page } = source
  return <aside className="ao-panel ao-source" aria-label="Source">
    <Loads key={id} from={sources.of(id)} says="Getting the source" lines={8}>{({ file, title, pages }) => {
      const isPdf = file.type === 'application/pdf', where = page === undefined ? pages === undefined ? '' : pages === 1 ? '1 page' : `${pages} pages` : pages === undefined ? `Page ${page}` : `Page ${page} of ${pages}`
      return <>
        <div className="ao-panel-head"><span className="ao-who"><b title={title}>{title}</b><small>{where}</small></span><IconPress says="Open in a new tab" icon="front" off={!isPdf} onPress={() => { openBeside(file, page) }} /><IconPress says="Close" icon="close" onPress={onClose} /></div>
        {isPdf ? <iframe key={page} ref={showsFile(file, page)} title={`${title}, ${where}`} /> : <p className="ao-empty">Only a PDF can be shown here</p>}
      </>
    }}</Loads>
  </aside>
}
