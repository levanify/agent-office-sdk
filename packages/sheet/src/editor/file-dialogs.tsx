import { isRefusal } from '@office/core'
import { mappedRegions, maximumMappings, type RangeMapping } from '../changing/outside-books.ts'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Press, Question, useRead } from '@office/draw/editor'
import { ChooseFile } from './choose-file.tsx'
import { chosenCells } from './cells-entry.tsx'
import { withSheet } from './command-edits.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { citeSource, linkTo, setOutsideLinks } from './raw-edits.ts'

const close = (view: Open['view']): void => { view.openDialog(undefined) }
const cancel = (view: Open['view']): ReactNode => <Press says="Cancel" look="plain" onPress={() => { close(view) }} />
const firstCell = (view: Open['view']): string => chosenCells(view).split(':')[0] ?? ''
export function FileLinkDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [at] = useState(() => firstCell(view)), [file, setFile] = useState(''), [cells, setCells] = useState(''), wanted = cells.trim()
  const go = (): void => { close(view); if (edit([linkTo(withSheet(view, at), file, wanted)], 'Take numbers from another file') && view.panel !== 'files') view.openPanel('files') }
  return <Question title="Take numbers from another file" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Link" look="main" off={file === '' || wanted === ''} onPress={go} /></>}>
    <div className="ao-stack"><ChooseFile view={view} value={file} onChoose={setFile} /><Entry says="Its cells" value={cells} hint="Revenue!D6, or D6:F9" onChange={setCells} /><p className="ao-quiet">They go into {at} and the cells after it. We tell you when the other file changes</p></div>
  </Question>
}
export function OutsideDialog({ view }: Open): ReactNode {
  const books = useRead(view.host, ({ reader }) => reader.outside.map((o) => ({ value: String(o.number), says: o.name === '' ? `Workbook ${o.number}` : o.name }))), [book, setBook] = useState(() => String(view.book.outside[0]?.number ?? '')), [file, setFile] = useState('')
  const [pairs, setPairs] = useState<readonly RangeMapping[]>([])
  const rangeMap = pairs.map(({ from, to }) => ({ from: from.trim(), to: to.trim() })), check = mappedRegions(rangeMap)
  const change = (index: number, value: RangeMapping): void => { setPairs(pairs.map((pair, i) => i === index ? value : pair)) }
  const go = (): void => {
    close(view)
    view.edit([setOutsideLinks(book, { artifact: file, ...(rangeMap.length === 0 ? {} : { rangeMap }) })], 'Use a file here in place of another workbook')
  }
  return <Question title="Use a file here instead" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Use it" look="main" off={file === '' || book === '' || isRefusal(check)} onPress={go} /></>}>
    <div className="ao-stack">
      <Chosen says="In place of" value={book} options={books} onChoose={(next) => { setBook(next); setPairs([]) }} />
      <ChooseFile view={view} value={file} onChoose={setFile} />
      <p className="ao-quiet">{pairs.length === 0 ? 'Links use the same sheet and cell addresses. Add a mapping if the cells moved.' : 'Include every linked cell. Each pair of ranges must have the same number of rows and columns.'}</p>
      {pairs.map((pair, i) => <fieldset className="ao-stack" key={i}>
        <legend>Mapping {i + 1}</legend>
        <Entry says={`Original range ${i + 1}`} value={pair.from} hint="Plan!A1:C4" onChange={(from) => { change(i, { ...pair, from }) }} />
        <Entry says={`New range ${i + 1}`} value={pair.to} hint="Forecast!D6:F9" onChange={(to) => { change(i, { ...pair, to }) }} />
        <Press says={`Remove mapping ${i + 1}`} look="plain" onPress={() => { setPairs(pairs.filter((_, n) => n !== i)) }} />
      </fieldset>)}
      {isRefusal(check) ? <p role="alert">{check.message}</p> : null}
      <Press says="Add mapping" look="plain" off={pairs.length >= maximumMappings} onPress={() => { setPairs([...pairs, { from: '', to: '' }]) }} />
    </div>
  </Question>
}
export function SourceDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [at] = useState(() => firstCell(view)), [web, setWeb] = useState(''), [quote, setQuote] = useState(''), [note, setNote] = useState(''), address = web.trim() === '' ? undefined : /^https?:\/\//i.test(web.trim()) ? web.trim() : `https://${web.trim()}`
  const source = { ...(address === undefined ? {} : { web: address }), ...(quote.trim() === '' ? {} : { quote: quote.trim() }), ...(note.trim() === '' ? {} : { note: note.trim() }) }
  const go = (): void => { close(view); if (edit([citeSource(withSheet(view, at), source)], 'Add a source') && view.panel !== 'files') view.openPanel('files') }
  return <Question title={`Where does ${at} come from?`} onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Save" look="main" off={address === undefined && note.trim() === ''} onPress={go} /></>}>
    <div className="ao-stack"><Entry says="Web page" value={web} hint="example.com/report" onChange={setWeb} /><Entry says="What it says there" value={quote} hint="The words or the number" onChange={setQuote} /><Entry says="Or why this is so" value={note} hint="When there is nothing to show" onChange={setNote} /></div>
  </Question>
}
