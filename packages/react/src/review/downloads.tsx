import { useState, type ReactNode } from 'react'
import { stateWords, type FileKind } from '@office/core'
import { Menu, Press, Question, type MenuItem } from '@office/draw/editor'
import type { DownloadFormat, DownloadReady } from '../connection/papers.ts'
import { Wrong } from '../controls/loads.tsx'
import { startDownload } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

interface Wanted { readonly format: DownloadFormat; readonly numbersOnly?: boolean; readonly toRefresh?: boolean; readonly place?: string }
interface Asked { readonly wanted: Wanted; readonly ready: DownloadReady }
const officeNames: Readonly<Record<FileKind, string>> = { spreadsheet: 'Excel file', deck: 'PowerPoint file', document: 'Word file' }
const titleOf = ({ notCurrent, notCheckable, notExact }: DownloadReady): string => notCurrent.length > 0 ? 'Some numbers in it are not current' : notCheckable > 0 ? 'Some numbers in it could not be checked' : notExact.length > 0 ? 'Some of it looks different in this file' : 'Before you download'
const inWords = ({ state, lastKnown, now, formulaRemoved }: DownloadReady['notCurrent'][number]): string =>
  [`${stateWords[state] ?? state}${lastKnown === undefined || lastKnown === null ? '' : `, shown as ${String(lastKnown)}`}`, ...now === undefined ? [] : [`now ${now}`], ...formulaRemoved === true ? ['its formula is left out'] : []].join(', ')

const sheetOf = (place: string): string => { const at = place.lastIndexOf('!'); return at < 0 ? place : place.slice(0, at) }
export function Downloads({ id, kind, full, uploaded, place }: { readonly id: string; readonly kind: FileKind; readonly full: boolean; readonly uploaded: boolean; readonly place: string | undefined }): ReactNode {
  const { papers, follow, say, finished } = useConnection(), work = useWork(), [asked, setAsked] = useState<Asked | undefined>(undefined), [toRefresh, setToRefresh] = useState(false), doubt = asked?.ready
  const save = (ready: DownloadReady): void => {
    if (ready.url === undefined) return
    startDownload(ready.url)
    if (ready.list !== undefined) startDownload(ready.list)
    if (ready.copy === 'clean') say('This is a clean copy: without notes, comments and other parts that you cannot see')
  }
  const get = (wanted: Wanted, isAgreed = false): void => {
    work.run(async () => {
      await finished(id)
      const { format, ...more } = wanted, ready = await papers.download(id, format, more)
      follow(ready, () => { if (ready.url === undefined) get(wanted, true); else if (!isAgreed && ready.notCurrent.length + ready.notCheckable + ready.notExact.length + ready.notes.length > 0) setAsked({ wanted, ready }); else save(ready) })
    })
  }
  const leave = (): void => { setAsked(undefined); setToRefresh(false) }, isOld = doubt?.notCurrent.some((n) => n.state === 'may_be_old' || n.state === 'out_of_date') === true, losesFormulas = kind === 'spreadsheet' && asked?.wanted.format === 'office' && doubt?.notCurrent.some((n) => n.formulaRemoved === true) === true
  const stillHold = ({ wanted, ready }: Asked): void => { leave(); work.run(async () => { follow(await papers.stillHold(id, ready.revision), () => { get(wanted) }) }) }
  const items: readonly MenuItem[] = [
    { says: officeNames[kind], icon: kind === 'spreadsheet' ? 'sheet' : kind === 'deck' ? 'deck' : 'doc', onPress: () => { get({ format: 'office' }) } },
    ...kind === 'spreadsheet' ? [{ says: 'Excel file with numbers instead of formulas', onPress: () => { get({ format: 'office', numbersOnly: true }) } }] : [],
    { says: 'PDF', icon: 'file', onPress: () => { get({ format: 'pdf' }) } },
    ...kind === 'spreadsheet' ? [{ says: 'This sheet as CSV', onPress: () => { get({ format: 'csv', ...(place === undefined ? {} : { place: sheetOf(place) }) }) } }] : [],
    ...full && uploaded ? [{ says: 'The file as it was uploaded', lineAbove: true, onPress: () => { get({ format: 'original' }) } }] : [],
  ]
  return <>
    <Menu says="Download" icon="download" items={items} off={work.busy} />
    {work.failure === undefined ? null : <Question title="This could not be downloaded" onLeave={work.clear} buttons={<Press says="Close" look="main" onPress={work.clear} />}><Wrong failure={work.failure} /></Question>}
    {toRefresh ? <Question title="Numbers in this copy can be wrong" onLeave={leave} buttons={<><Press says="Cancel" look="plain" onPress={leave} /><Press says="I understand. Download it" look="main" onPress={() => { leave(); get({ format: 'office', toRefresh: true }, true) }} /></>}>
      <p>This copy keeps every formula, so that Excel can calculate it again with the add-in.</p>
      <p>On a computer without the add-in, a formula such as IFERROR turns a missing number into a plain one. Then a number is wrong, and nothing shows it. Give this copy only to somebody who has the add-in.</p>
      <p className="ao-hint">The history of the file keeps that you took this copy.</p>
    </Question> : asked === undefined || doubt === undefined ? null : <Question title={titleOf(doubt)} onLeave={leave} buttons={<><Press says="Cancel" look="plain" onPress={leave} /><Press says="Download it anyway" look="main" onPress={() => { save(doubt); leave() }} /></>}>
      {doubt.notes.map((note) => <p key={note}>{note}.</p>)}
      {doubt.notCurrent.length === 0 ? null : <p>{[doubt.list === undefined ? kind === 'spreadsheet' ? '' : 'The file shows them as they were, and nothing in it says so.' : 'The file cannot say so for each of them, so a list comes with it.', doubt.notCurrent.some((n) => n.state === 'changed') ? 'Linked numbers can be updated before you download.' : ''].join(' ')}</p>}
      {doubt.notCurrent.length === 0 ? null : <ul className="ao-doubts">{doubt.notCurrent.map((n) => <li key={n.place}><b>{n.place}</b> {inWords(n)}</li>)}</ul>}
      {full && kind === 'spreadsheet' && isOld ? <div className="ao-doubt-way"><p>Do you know that the old numbers are still right? They then count as saved numbers, with your name and the day.</p><Press says="They still hold" look="plain" onPress={() => { stillHold(asked) }} /></div> : null}
      {full && losesFormulas ? <div className="ao-doubt-way"><p>Do you have the add-in? Take a copy with all formulas, and refresh it in Excel.</p><Press says="Copy to refresh in Excel" look="plain" onPress={() => { setToRefresh(true) }} /></div> : null}
      {doubt.more ? <p className="ao-hint">{doubt.list === undefined ? 'There are more than these' : 'There are more than these. The list has all of them'}</p> : null}
      {doubt.notExact.length === 0 ? null : <><p>These are shown only approximately:</p><ul className="ao-doubts">{doubt.notExact.map((n) => <li key={n}>{n}</li>)}</ul></>}
      {doubt.notCheckable === 0 ? null : <p>{doubt.notCheckable === 1 ? 'One number comes' : `${doubt.notCheckable} numbers come`} from files that you cannot open. We cannot tell you whether {doubt.notCheckable === 1 ? 'it is' : 'they are'} current. Somebody who can open those files can.</p>}
    </Question>}
  </>
}
