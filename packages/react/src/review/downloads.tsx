import { useState, type ReactNode } from 'react'
import type { FileKind } from '@office/core'
import { Menu, Press, Question, type MenuItem } from '@office/draw/editor'
import type { DownloadFormat, DownloadReady } from '../connection/papers.ts'
import { Wrong } from '../controls/loads.tsx'
import { startDownload } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

interface Wanted { readonly format: DownloadFormat; readonly numbersOnly?: boolean; readonly place?: string }
const officeNames: Readonly<Record<FileKind, string>> = { spreadsheet: 'Excel file', deck: 'PowerPoint file', document: 'Word file' }
const states: Readonly<Record<string, string>> = { may_be_old: 'may be old', out_of_date: 'is out of date', missing: 'is missing', changed: 'is not what its source says now', gone: 'comes from a place that is not there any more', not_checked_yet: 'has not been checked yet' }
const shown = 8

const sheetOf = (place: string): string => { const at = place.lastIndexOf('!'); return at < 0 ? place : place.slice(0, at) }
export function Downloads({ id, kind, full, place }: { readonly id: string; readonly kind: FileKind; readonly full: boolean; readonly place: string | undefined }): ReactNode {
  const { papers, follow, say, finished } = useConnection(), work = useWork(), [doubt, setDoubt] = useState<DownloadReady | undefined>(undefined)
  const save = (ready: DownloadReady): void => {
    if (ready.url === undefined) return
    startDownload(ready.url)
    if (ready.copy === 'clean') say('This is a clean copy: without notes, comments and other parts that you cannot see')
  }
  const get = (wanted: Wanted): void => {
    work.run(async () => {
      await finished(id)
      const { format, ...more } = wanted, ready = await papers.download(id, format, more)
      follow(ready, () => { if (ready.url === undefined) get(wanted); else if (ready.notCurrent.length + ready.notCheckable > 0) setDoubt(ready); else save(ready) })
    })
  }
  const items: readonly MenuItem[] = [
    { says: officeNames[kind], icon: kind === 'spreadsheet' ? 'sheet' : kind === 'deck' ? 'deck' : 'doc', onPress: () => { get({ format: 'office' }) } },
    ...kind === 'spreadsheet' ? [{ says: 'Excel file with numbers instead of formulas', onPress: () => { get({ format: 'office', numbersOnly: true }) } }] : [],
    { says: 'PDF', icon: 'file', onPress: () => { get({ format: 'pdf' }) } },
    ...kind === 'spreadsheet' ? [{ says: 'This sheet as CSV', onPress: () => { get({ format: 'csv', ...(place === undefined ? {} : { place: sheetOf(place) }) }) } }] : [],
    ...full ? [{ says: 'The file as it was uploaded', lineAbove: true, onPress: () => { get({ format: 'original' }) } }] : [],
  ]
  return <>
    <Menu says="Download" icon="download" items={items} off={work.busy} />
    {work.failure === undefined ? null : <Question title="This could not be downloaded" onLeave={work.clear} buttons={<Press says="Close" look="main" onPress={work.clear} />}><Wrong failure={work.failure} /></Question>}
    {doubt === undefined ? null : <Question title={doubt.notCurrent.length > 0 ? 'Some numbers in it are not current' : 'Some numbers in it could not be checked'} onLeave={() => { setDoubt(undefined) }} buttons={<><Press says="Cancel" look="plain" onPress={() => { setDoubt(undefined) }} /><Press says="Download it anyway" look="main" onPress={() => { save(doubt); setDoubt(undefined) }} /></>}>
      {doubt.notCurrent.length === 0 ? null : <p>The file shows them as they were, and nothing in it says so. Linked numbers can be updated before you download.</p>}
      <ul className="ao-doubts">{doubt.notCurrent.slice(0, shown).map((n) => <li key={n.place}><b>{n.place}</b> {states[n.state] ?? n.state}{n.lastKnown === undefined || n.lastKnown === null ? '' : `, shown as ${String(n.lastKnown)}`}{n.now === undefined ? '' : `, now ${n.now}`}</li>)}</ul>
      {doubt.notCurrent.length > shown ? <p className="ao-hint">And {doubt.more ? 'at least ' : ''}{doubt.notCurrent.length - shown} more</p> : null}
      {doubt.notCheckable === 0 ? null : <p>{doubt.notCheckable === 1 ? 'One number comes' : `${doubt.notCheckable} numbers come`} from files that you cannot open. We cannot tell you whether {doubt.notCheckable === 1 ? 'it is' : 'they are'} current. Somebody who can open those files can.</p>}
    </Question>}
  </>
}
