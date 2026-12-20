import { pastedPareto } from './pareto-input.ts'
import { useState, type ReactNode } from 'react'
import { chartKinds, type ChartKind } from '@office/draw'
import { chartKindNames, Chosen, Entry, firstNumbers, Press, Question, usePart } from '@office/draw/editor'
import type { DeckView, DialogName } from './deck-view.ts'
import { FileLinkDialog } from './file-link-dialog.tsx'
import { linkTargetOf } from './link-target.ts'
import type { Open } from './panel-fields.tsx'
import { pastedMekko, type MekkoOrder } from './mekko-input.ts'
import { placeInMiddle } from './placing.ts'
import { CalendarFields, initialCalendar, pastedTimeline } from './timeline-input.tsx'
import { addChart, addMekko, addShape, citeSource, setHyperlink, setSlide } from './raw-edits.ts'

export const close = (view: DeckView): void => { view.openDialog(undefined) }
const cancel = (view: DeckView): ReactNode => <Press says="Cancel" look="plain" onPress={() => { close(view) }} />
const whole = (text: string, most: number): number | undefined => { const n = Number(text); return Number.isInteger(n) && n >= 1 && n <= most ? n : undefined }
function TableDialog({ view }: Open): ReactNode {
  const [rows, setRows] = useState('3'), [columns, setColumns] = useState('4'), high = whole(rows, 100), wide = whole(columns, 50)
  return <Question title="Add a table" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Add" look="main" off={high === undefined || wide === undefined} onPress={() => { close(view); placeInMiddle(view, 'table', high, wide) }} /></>}>
    <div className="ao-pair"><Entry says="Rows" value={rows} onChange={setRows} /><Entry says="Columns" value={columns} onChange={setColumns} /></div>
  </Question>
}
const firstNumbersOf = (kind: ChartKind): (typeof firstNumbers)[keyof typeof firstNumbers] => (kind === 'bridge' || kind === 'football_field' ? firstNumbers[kind] : kind === 'scatter' ? firstNumbers.points : kind === 'bubble' ? firstNumbers.bubbles : kind === 'pie' || kind === 'doughnut' || kind === 'growth_line' ? firstNumbers.one : firstNumbers.table)
function ChartDialog({ view }: Open): ReactNode {
  const [kind, setKind] = useState<ChartKind | 'timeline' | 'mekko' | 'marimekko' | 'pareto'>('column'), [title, setTitle] = useState('')
  const [calendar, setCalendar] = useState(initialCalendar)
  const preview = kind === 'timeline' ? pastedTimeline(calendar) : undefined
  const [categories, setCategories] = useState('Issue,Cases\nDelivery,2\nQuality,5\nBilling,3'), [percent, setPercent] = useState('')
  const ranking = kind === 'pareto' ? pastedPareto(categories, percent) : undefined
  const units = useState('Region,Width,Price\nNorth,2,5\nSouth,3,10')
  const shares = useState('Region,Base,New\nEast,30,10\nWest,10,50')
  const weighted = useState('Region,Width,Base,New\nEast,1,30,10\nWest,1,10,50')
  const [basis, setBasis] = useState<'totals' | 'column'>('totals'), [direction, setDirection] = useState('vertical')
  const [order, setOrder] = useState<MekkoOrder>('input'), [cutoff, setCutoff] = useState('')
  const source = kind === 'mekko' ? 'units' : basis, [data, setData] = source === 'units' ? units : source === 'column' ? weighted : shares
  const options = [...chartKinds.map((value) => ({ value, says: chartKindNames[value] })), { value: 'timeline', says: 'Project timeline' } as const, { value: 'pareto', says: 'Pareto' } as const, { value: 'mekko', says: 'Mekko with units' } as const, { value: 'marimekko', says: 'Marimekko · percentage' } as const]
  const input = kind === 'mekko' ? pastedMekko(data, 'units', order, cutoff) : kind === 'marimekko' ? pastedMekko(data, basis) : undefined
  const go = (): void => {
    const { width, height } = view.deck.size
    const position = { x: width * 0.06, y: height * 0.2, width: width * 0.88, height: height * 0.72 }
    if (kind === 'timeline') {
      if (typeof preview !== 'object') return
      const more = { timeline: preview.source, ...title.trim() === '' ? {} : { name: title.trim() } }
      if (view.editNew([addShape(view.choice.slide, kind, position, more)], 'Add a project timeline')) close(view)
      return
    }
    if (kind === 'pareto') {
      if (typeof ranking !== 'object') return
      close(view)
      if (view.editNew([{ ...addChart(view.choice.slide, 'combo', ranking.data, title.trim()), pareto: ranking.pareto }], 'Add a Pareto chart') && view.panel !== 'chart') view.openPanel('chart')
      return
    }
    if (kind === 'mekko' || kind === 'marimekko') {
      if (typeof input !== 'object') return
      if (view.editNew([addMekko(view.choice.slide, input, position, direction === 'horizontal', title)], 'Add a Mekko')) close(view)
      return
    }
    close(view)
    if (view.editNew([addChart(view.choice.slide, kind, firstNumbersOf(kind), title.trim())], 'Add a chart') && view.panel !== 'chart') view.openPanel('chart')
  }
  return <Question title="Add a chart" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Add" look="main" off={typeof preview === 'string' || typeof input === 'string' || typeof ranking === 'string'} onPress={go} /></>}>
    <div className="ao-stack">
      <Chosen says="Kind" value={kind} options={options} onChoose={setKind} />
      {preview !== undefined ? <>
        <Entry says="Group name" value={title} hint="Timeline" onChange={setTitle} />
        <CalendarFields draft={calendar} change={setCalendar} preview={preview} />
      </> : kind === 'pareto' ? <>
        <Entry says="Title" value={title} hint="No title" onChange={setTitle} />
        <Entry says="Threshold percent" kind="number" value={percent} hint="Optional" onChange={setPercent} />
        <p className="ao-quiet">Paste categories and amounts with headings. The chart ranks them and draws the cumulative percentage on the right axis.</p>
        <label className="ao-stack">Category data<textarea rows={6} spellCheck={false} value={categories} onChange={(event) => { setCategories(event.currentTarget.value) }} /></label>
        {typeof ranking === 'string' ? <p role="alert">{ranking}</p> : null}
      </> : input === undefined ? <><Entry says="Title" value={title} hint="No title" onChange={setTitle} /><p className="ao-quiet">It starts with example numbers. Type yours in the panel, or take them from a spreadsheet there</p></> : <>
        <Entry says="Group name" value={title} hint="Mekko" onChange={setTitle} />
        <Chosen says="Orientation" value={direction} options={[{ value: 'vertical', says: 'Vertical' }, { value: 'horizontal', says: 'Horizontal' }]} onChoose={setDirection} />
        {kind === 'marimekko' ? <Chosen says="Widths from" value={basis} options={[{ value: 'totals', says: 'Category totals' }, { value: 'column', says: 'Second column' }]} onChoose={setBasis} /> : null}
        {kind === 'mekko' ? <div className="ao-pair">
          <Chosen says="Category order" value={order} options={[{ value: 'input', says: 'As pasted' }, { value: 'width', says: 'Widest first' }, { value: 'total', says: 'Highest total first' }]} onChoose={setOrder} />
          <Entry says="Categories before Other" kind="number" value={cutoff} hint="Keep all" onChange={setCutoff} />
        </div> : null}
        <p>Paste cells with headings. Put categories first, {source === 'totals' ? '' : 'then widths, '}then one column per series. This creates editable shapes with no live data link.</p>
        <label className="ao-stack">Chart data<textarea rows={6} spellCheck={false} value={data} onChange={(event) => { setData(event.currentTarget.value) }} /></label>
        {typeof input === 'string' ? <p role="alert">{input}</p> : null}
      </>}
    </div>
  </Question>
}
function WebLinkDialog({ view }: Open): ReactNode {
  const [target] = useState(() => linkTargetOf(view)), [to, setTo] = useState(target.to), wanted = to.trim(), slide = /^(?:slide\s*)?(\d+)$/i.exec(wanted)?.[1], address = slide === undefined ? /^[a-z][a-z\d+.-]*:/i.test(wanted) ? wanted : wanted.includes('@') && !wanted.includes('/') ? `mailto:${wanted}` : `https://${wanted}` : `Slide ${slide}`
  const set = (next: string | null, says: string): void => { close(view); view.edit([setHyperlink(target.at, next, target.how)], says) }
  return <Question title={target.to === '' ? 'Add a link' : 'Change the link'} onLeave={() => { close(view) }} buttons={<>{cancel(view)}{target.to === '' ? null : <Press says="Remove the link" look="plain" onPress={() => { set(null, 'Remove a link') }} />}<Press says="Save" look="main" off={wanted === ''} onPress={() => { set(address, 'Add a link') }} /></>}>
    <Entry says="A web page, an email address or a slide" value={to} hint="example.com or Slide 4" onChange={setTo} /><p className="ao-quiet">{target.how.whole === true ? 'The whole shape leads there' : 'The words you chose lead there'}</p>
  </Question>
}
function SectionDialog({ view }: Open): ReactNode {
  const [name, setName] = useState(''), go = (): void => { const { slide } = view.choice; close(view); view.edit([setSlide(slide, { section: name.trim() })], 'Begin a section') }
  return <Question title="Begin a section here" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Begin" look="main" off={name.trim() === ''} onPress={go} /></>}><Entry says="Name" value={name} onChange={setName} /></Question>
}
function PictureDialog({ view }: Open): ReactNode {
  const instead = usePart(view.followers, 'state', () => view.look.shapes.length === 1 && view.look.shapes[0]?.kind === 'picture'), take = (files: readonly File[]): void => { const [first] = files; close(view); if (first === undefined) return; if (instead) view.putInstead(first); else view.putFiles(files) }
  return <Question title={instead ? 'Replace the picture' : 'Add a picture'} onLeave={() => { close(view) }} buttons={cancel(view)}>
    <label className="ao-drop-files" onDragOver={(event) => { event.preventDefault() }} onDrop={(event) => { event.preventDefault(); take([...event.dataTransfer.files]) }}><b>Choose a picture</b><span>or drop it here</span><input type="file" accept="image/*" multiple={!instead} onChange={(event) => { take([...(event.currentTarget.files ?? [])]) }} /></label>
    <p className="ao-quiet">You can also drop pictures on the slide, or paste them</p>
  </Question>
}
function SourceDialog({ view }: Open): ReactNode {
  const one = usePart(view.followers, 'state', () => view.look.shapes.length === 1), [web, setWeb] = useState(''), [quote, setQuote] = useState(''), [note, setNote] = useState(''), address = web.trim() === '' ? undefined : /^https?:\/\//i.test(web.trim()) ? web.trim() : `https://${web.trim()}`, empty = address === undefined && note.trim() === ''
  const source = { ...(address === undefined ? {} : { web: address }), ...(quote.trim() === '' ? {} : { quote: quote.trim() }), ...(note.trim() === '' ? {} : { note: note.trim() }) }
  const go = (): void => { const [at] = view.addresses; close(view); if (at !== undefined && view.edit([citeSource(at, source)], 'Add a source') && view.panel !== 'sources') view.openPanel('sources') }
  return <Question title="Where does this come from?" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Save" look="main" off={empty || !one} onPress={go} /></>}>
    <div className="ao-stack"><Entry says="Web page" value={web} hint="example.com/report" onChange={setWeb} /><Entry says="What it says there" value={quote} hint="The words or the number" onChange={setQuote} /><Entry says="Or why this is so" value={note} hint="When there is nothing to show" onChange={setNote} /></div>
  </Question>
}
function Dialog({ view, name }: Open & { readonly name: DialogName }): ReactNode {
  switch (name) {
    case 'table': return <TableDialog view={view} />
    case 'chart': return <ChartDialog view={view} />
    case 'webLink': return <WebLinkDialog view={view} />
    case 'fileLink': return <FileLinkDialog view={view} />
    case 'section': return <SectionDialog view={view} />
    case 'picture': return <PictureDialog view={view} />
    case 'source': return <SourceDialog view={view} />
  }
}
export function Dialogs({ view }: Open): ReactNode {
  const name = usePart(view.followers, 'state', () => view.dialog)
  return name === undefined ? null : <Dialog key={name} view={view} name={name} />
}
