import type { ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import { isFile } from '../connection/library.ts'
import { KindIcon, kindNames } from '../controls/kind-icon.tsx'
import { Loads, Nothing, Wrong } from '../controls/loads.tsx'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

export function BinScreen(): ReactNode {
  const { library, follow, say } = useConnection(), work = useWork()
  const back = (id: string, title: string): void => { work.run(async () => { follow(await library.bringBack(id), () => { say(`"${title}" is back where it was`) }) }) }
  return <section className="ao-files" aria-label="Bin">
    <header className="ao-files-head"><h1 className="ao-crumbs"><span>Bin</span></h1></header>
    <p className="ao-hint">What is here stays for 30 days, and is then gone for good</p>
    <Wrong failure={work.failure} />
    <Loads from={library.bin} says="Getting the bin" lines={6}>{(entries) => entries.length === 0 ? <Nothing title="The bin is empty" /> : <ul className="ao-rows">{entries.map((entry) => <li key={entry.id} className="ao-entry"><span className="ao-row-name"><KindIcon kind={entry.kind} /><span>{entry.title}</span></span><span className="ao-row-kind">{kindNames[entry.kind]}</span><Press says="Bring back" look="plain" off={work.busy} onPress={() => { back(entry.id, entry.title) }} /></li>)}</ul>}</Loads>
  </section>
}
export function SharedScreen(): ReactNode {
  const { library } = useConnection(), office = useOffice()
  return <section className="ao-files" aria-label="Shared with me">
    <header className="ao-files-head"><h1 className="ao-crumbs"><span>Shared with me</span></h1></header>
    <Loads from={library.shared} says="Getting what is shared with you" lines={6}>{(entries) => entries.length === 0 ? <Nothing title="Nothing here yet"><p>Files that somebody shares with you alone appear here</p></Nothing> : <ul className="ao-rows">{entries.map((entry) => <li key={entry.id} className="ao-entry"><button type="button" className="ao-row-name" onClick={() => { if (isFile(entry.kind)) office.open(entry.id); else office.show({ at: 'files', folder: entry.id }) }}><KindIcon kind={entry.kind} /><span>{entry.title}</span></button><span className="ao-row-kind">{kindNames[entry.kind]}</span></li>)}</ul>}</Loads>
  </section>
}
