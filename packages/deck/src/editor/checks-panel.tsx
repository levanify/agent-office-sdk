import { useState, type ReactNode } from 'react'
import { Empty, Part, Press, usePartOfFile } from '@office/draw/editor'
import { findingKinds, slideFindings, type Finding, type FindingKind } from './deck-checks.ts'
import type { Open } from './panel-fields.tsx'
import { Places } from './review-panels.tsx'
import { slowly } from './slowly.ts'

const titles: Readonly<Record<FindingKind, string>> = { text: 'Text that does not fit', link: 'Links that are not current', source: 'Numbers without a source', outside: 'Beside the slide' }
const most = 100
export function ChecksPanel({ view }: Open): ReactNode {
  const version = usePartOfFile(view.host, (v) => v.version), [done, setDone] = useState<{ readonly list: readonly Finding[]; readonly version: number }>(), [busy, setBusy] = useState(false)
  const check = (): void => { setBusy(true); slowly(view.lifetime, slideFindings(view.deck, view.pages, view.links.all), (list) => { setBusy(false); setDone({ list, version: view.host.view().version }) }) }
  return <>
    <div className="ao-panel-part"><Press says={busy ? 'Checking' : done === undefined ? 'Check the deck' : 'Check again'} look={done === undefined || done.version !== version ? 'main' : 'plain'} off={busy} onPress={check} />{done !== undefined && done.version !== version ? <p className="ao-quiet">The deck has changed since the last check</p> : null}</div>
    {done === undefined ? <Empty>We look for text that does not fit, old links, numbers without a source and shapes beside the slide</Empty> : done.list.length === 0 ? <Empty>Nothing to fix</Empty> : findingKinds.map((kind) => {
      const own = done.list.filter((f) => f.kind === kind)
      return own.length === 0 ? null : <Part key={kind} title={`${titles[kind]} (${own.length})`}><Places view={view} list={own.slice(0, most)} />{own.length > most ? <p className="ao-quiet">These are the first {most}</p> : null}</Part>
    })}
  </>
}
