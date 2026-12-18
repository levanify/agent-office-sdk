import { useState, type ReactNode } from 'react'
import { Press, usePart, usePartOfFile } from '@office/draw/editor'
import { addressOf } from '../model/address.ts'
import { checksOf, type CheckList } from './doc-checks.ts'
import type { DocView } from './doc-view.ts'
import { Empty, Jump, Part, type Open } from './panel-fields.tsx'

const most = 60
const check = ({ doc, links }: DocView): { readonly version: number; readonly lists: readonly CheckList[] } => ({ version: doc.version, lists: checksOf(doc, links.all, (at) => addressOf(doc, at)).filter((l) => l.places.length > 0) })
export function ChecksPanel({ view }: Open): ReactNode {
  const [{ lists, version }, setDone] = useState(() => check(view)), now = usePartOfFile(view.host, (v) => v.version), drawn = usePart(view.followers, 'frame', () => view.notExact)
  return <>
    {now === version ? null : <div className="ao-panel-part"><p className="ao-quiet">The document has changed since this check</p><div className="ao-sides"><Press says="Check again" look="main" onPress={() => { setDone(check(view)) }} /></div></div>}
    {lists.length === 0 ? <Empty>Nothing to look at. Links are up to date, and headings, tables and pictures are in order</Empty> : lists.map((l) => <Part key={l.title} title={`${l.title} (${l.places.length})`}><p className="ao-quiet">{l.says}</p><div className="ao-list">{l.places.slice(0, most).map((p, i) => <Jump key={`${p.at} ${i + 1}`} view={view} at={p.at} title={p.title} says={p.says} />)}</div>{l.places.length > most ? <p className="ao-quiet">These are the first {most}</p> : null}</Part>)}
    {drawn.length === 0 ? null : <Part title="Shown a little differently than in Word"><ul className="ao-plain-list">{drawn.map((says) => <li key={says}>{says}</li>)}</ul></Part>}
  </>
}
