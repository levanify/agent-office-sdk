import { useState, type ReactNode } from 'react'
import { Press, Question, usePart, useRead } from '@office/draw/editor'
import { ChartCellsDialog, ChartDialog } from './chart-dialogs.tsx'
import { breakHere } from './command-edits.ts'
import type { DialogName, DocView } from './doc-view.ts'
import { anchorHere, linkTargetOf, wordsHere } from './link-target.ts'
import { specialSigns } from './names.data.ts'
import { NumberLinkDialog } from './number-link-dialog.tsx'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { putInstead } from './put-files.ts'
import { addCaption, addFootnote, addReference, addTable, citeSource, insertContents, setBibliographySource, setHyperlink, type Beside } from './raw-edits.ts'
import { captionNear, captionTargets, referenceTargets, shownKinds } from './reference-targets.ts'
import { textIn } from './stretch-edits.ts'

const close = (view: DocView): void => { view.openDialog(undefined) }
const cancel = (view: DocView): ReactNode => <Press says="Cancel" look="plain" onPress={() => { close(view) }} />
const whole = (text: string, most: number): number | undefined => { const n = Number(text); return Number.isInteger(n) && n >= 1 && n <= most ? n : undefined }
const besideHere = (view: DocView): Beside => { const { block } = view.over.from; return textIn(view.doc, block) === '' ? { before: block } : { after: block } }
function TableDialog({ view }: Open): ReactNode {
  const [rows, setRows] = useState('3'), [columns, setColumns] = useState('4'), high = whole(rows, 500), wide = whole(columns, 40)
  const go = (): void => {
    if (high === undefined || wide === undefined) return
    const { block } = view.over.from, empty = textIn(view.doc, block) === ''
    close(view)
    view.edit([addTable(empty ? { before: block } : { after: block }, Array.from({ length: high }, () => Array.from({ length: wide }, () => '')))], 'Add a table', empty ? { block, by: -high * wide, at: 0 } : { block, by: 1, at: 0 })
  }
  return <Question title="Add a table" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Add" look="main" off={high === undefined || wide === undefined} onPress={go} /></>}><div className="ao-pair"><Entry says="Rows" value={rows} onChange={setRows} /><Entry says="Columns" value={columns} onChange={setColumns} /></div></Question>
}
function PictureDialog({ view }: Open): ReactNode {
  const instead = usePart(view.followers, 'state', () => view.state.picture), take = (files: readonly File[]): void => { const [first] = files; close(view); if (first === undefined) return; if (instead !== undefined) putInstead(view, instead, first); else view.putFiles(files) }
  return <Question title={instead === undefined ? 'Add a picture' : 'Replace the picture'} onLeave={() => { close(view) }} buttons={cancel(view)}>
    <label className="ao-drop-files" onDragOver={(event) => { event.preventDefault() }} onDrop={(event) => { event.preventDefault(); take([...event.dataTransfer.files]) }}><b>Choose a picture</b><span>or drop it here</span><input type="file" accept="image/*" multiple={instead === undefined} onChange={(event) => { take([...event.currentTarget.files ?? []]) }} /></label>
    <p className="ao-quiet">You can also drop pictures on the page, or paste them</p>
  </Question>
}
function LinkDialog({ view }: Open): ReactNode {
  const [target] = useState(() => linkTargetOf(view)), [to, setTo] = useState(target.target), wanted = to.trim(), places = useRead(view.host, ({ reader }) => referenceTargets(reader).filter((t) => t.kind === 'heading')), place = places.find((p) => p.says.toLowerCase() === wanted.toLowerCase())
  const address = place?.at ?? (/^[a-z][a-z\d+.-]*:/i.test(wanted) ? wanted : wanted.includes('@') && !wanted.includes('/') ? `mailto:${wanted}` : `https://${wanted}`), none = target.from === target.to
  const set = (next: string | null, says: string): void => { close(view); view.edit([setHyperlink(target.block, next, { from: target.from, to: target.to })], says) }
  return <Question title={target.target === '' ? 'Add a link' : 'Change the link'} onLeave={() => { close(view) }} buttons={<>{cancel(view)}{target.target === '' ? null : <Press says="Remove the link" look="plain" onPress={() => { set(null, 'Remove a link') }} />}<Press says="Save" look="main" off={wanted === '' || none} onPress={() => { set(address, 'Link') }} /></>}>
    <div className="ao-stack"><Entry says="A web page, an email address or a heading" value={to} hint="example.com or Results" onChange={setTo} />
      {places.length === 0 ? null : <Chosen says="Or a heading of this document" value={place?.at ?? ''} options={[{ value: '', says: 'None' }, ...places.map((p) => ({ value: p.at, says: p.says }))]} onChoose={(at) => { setTo(places.find((p) => p.at === at)?.says ?? '') }} />}
      <p className="ao-quiet">{none ? 'Choose the words that should lead there first' : `"${target.words.slice(0, 80)}" leads there`}</p></div>
  </Question>
}
function FootnoteDialog({ view }: Open): ReactNode {
  const [text, setText] = useState(''), go = (): void => { const { block, at } = view.over.to; close(view); view.edit([addFootnote(block, at, text.trim())], 'Add a footnote') }
  return <Question title="Add a footnote" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Add" look="main" off={text.trim() === ''} onPress={go} /></>}><label className="ao-field">What it says<textarea className="ao-input" rows={3} value={text} onChange={(event) => { setText(event.currentTarget.value) }} /></label></Question>
}
function CaptionDialog({ view }: Open): ReactNode {
  const all = useRead(view.host, ({ reader }) => captionTargets(reader)), [near] = useState(() => captionNear(view)), [at, setAt] = useState(() => all.find((t) => t.at === near || t.block === near.split('/')[0])?.at ?? all[0]?.at ?? ''), now = all.find((t) => t.at === at), [label, setLabel] = useState(''), [text, setText] = useState('')
  const go = (): void => { close(view); view.edit([addCaption(at, text.trim(), label.trim() === '' ? undefined : label.trim())], 'Add a caption') }
  return <Question title="Add a caption" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Add" look="main" off={now === undefined || text.trim() === ''} onPress={go} /></>}>
    {all.length === 0 ? <p>A caption belongs to a table or a picture, and there is none in the text yet</p> : <div className="ao-stack"><Chosen says="For" value={at} options={all.map((t) => ({ value: t.at, says: t.says }))} onChoose={setAt} /><Entry says="What it says" value={text} onChange={setText} /><Entry says="Label" value={label} hint={now?.kind === 'table' ? 'Table' : 'Figure'} onChange={setLabel} /><p className="ao-quiet">It gets its number by itself</p></div>}
  </Question>
}
function PublicationDialog({ view }: Open): ReactNode {
  const [key, setKey] = useState(''), [author, setAuthor] = useState(''), [title, setTitle] = useState(''), [year, setYear] = useState(''), [url, setUrl] = useState('')
  const [style, setStyle] = useState<'author-year' | 'key'>('author-year'), [action, setAction] = useState<'cite' | 'update'>('cite')
  const ready = /^[A-Za-z0-9_-]{1,40}$/.test(key.trim()) && author.trim() !== '' && title.trim() !== '' && /^[1-9]\d{0,3}$/.test(year)
  const go = (): void => {
    const source = { key: key.trim(), author, title, year: Number(year), style, url: url.trim() === '' ? undefined : url.trim(), citeAt: action === 'cite' ? [view.over.to.block] : undefined }
    close(view)
    view.edit([setBibliographySource(source)], 'Update references')
  }
  return <Question title="Publication citation" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Save citation" look="main" off={!ready} onPress={go} /></>}>
    <div className="ao-stack">
      <Chosen says="Where" value={action} options={[{ value: 'cite', says: 'Cite at the end of this paragraph' }, { value: 'update', says: 'Update existing citations only' }]} onChoose={setAction} />
      <Entry says="Source key" value={key} hint="report-2026" onChange={setKey} />
      <p className="ao-quiet">Reuse a key to update all its citations and its entry in References.</p>
      <Entry says="Publication title" value={title} onChange={setTitle} />
      <div className="ao-pair"><Entry says="Author" value={author} onChange={setAuthor} /><Entry says="Year" value={year} onChange={setYear} /></div>
      <Entry says="Web address" value={url} hint="Optional" onChange={setUrl} />
      <Chosen says="Citation style" value={style} options={[{ value: 'author-year', says: 'Author and year' }, { value: 'key', says: 'Source key in brackets' }]} onChoose={setStyle} />
    </div>
  </Question>
}
function ReferenceDialog({ view }: Open): ReactNode {
  const all = useRead(view.host, ({ reader }) => referenceTargets(reader)), [at, setAt] = useState(() => all[0]?.at ?? ''), target = all.find((t) => t.at === at), [show, setShow] = useState(''), kinds = shownKinds(target), shown = kinds.some((k) => k.value === show) ? show : kinds[0]?.value ?? 'page'
  const go = (): void => { const { block, at: offset } = view.over.to; close(view); view.edit([addReference(block, offset, at, shown)], 'Add a reference') }
  return <Question title="Refer to another place" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Add" look="main" off={target === undefined} onPress={go} /></>}>
    {all.length === 0 ? <p>There are no headings, captions or footnotes to refer to yet</p> : <div className="ao-stack"><Chosen says="To" value={at} options={all.map((t) => ({ value: t.at, says: t.says }))} onChoose={setAt} /><Chosen says="Show" value={shown} options={kinds} onChoose={setShow} /><p className="ao-quiet">It changes by itself when numbers or pages change</p></div>}
  </Question>
}
const depths = ['1', '2', '3', '4', '5', '6'] as const
function ContentsDialog({ view }: Open): ReactNode {
  const [title, setTitle] = useState('Contents'), [to, setTo] = useState<(typeof depths)[number]>('3'), go = (): void => { const where = besideHere(view); close(view); view.edit([insertContents(where, 1, Number(to), title.trim())], 'Add a table of contents') }
  return <Question title="Add a table of contents" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Add" look="main" onPress={go} /></>}><div className="ao-stack"><Entry says="Title" value={title} hint="No title" onChange={setTitle} /><Chosen says="Headings down to level" value={to} options={depths.map((value) => ({ value, says: value }))} onChoose={setTo} /></div></Question>
}
function SourceDialog({ view }: Open): ReactNode {
  const [at] = useState(() => anchorHere(view)), [words] = useState(() => wordsHere(view, false).words), [web, setWeb] = useState(''), [quote, setQuote] = useState(''), [note, setNote] = useState(''), address = web.trim() === '' ? undefined : /^https?:\/\//i.test(web.trim()) ? web.trim() : `https://${web.trim()}`
  const source = { ...(address === undefined ? {} : { web: address }), ...(quote.trim() === '' ? {} : { quote: quote.trim() }), ...(note.trim() === '' ? {} : { note: note.trim() }) }, go = (): void => { close(view); if (view.edit([citeSource(at, source)], 'Add a source') && view.panel !== 'sources') view.openPanel('sources') }
  return <Question title="Where does this come from?" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Save" look="main" off={address === undefined && note.trim() === ''} onPress={go} /></>}>
    <div className="ao-stack"><p className="ao-quiet">{words === '' ? 'For this paragraph' : `For "${words.slice(0, 80)}"`}</p><Entry says="Web page" value={web} hint="example.com/report" onChange={setWeb} /><Entry says="What it says there" value={quote} hint="The words or the number" onChange={setQuote} /><Entry says="Or why this is so" value={note} hint="When there is nothing to show" onChange={setNote} /></div>
  </Question>
}
function SpecialDialog({ view }: Open): ReactNode {
  return <Question title="Special sign" onLeave={() => { close(view) }} buttons={cancel(view)}><div className="ao-signs">{specialSigns.map((sign) => <button key={sign} type="button" className="ao-press" aria-label={`Put in ${sign}`} onClick={() => { close(view); view.writing.writer.write(sign); view.takeKeys() }}>{sign}</button>)}</div></Question>
}
const starts = [{ value: 'next page', says: 'On the next page' }, { value: 'same page', says: 'On the same page' }, { value: 'even page', says: 'On the next even page' }, { value: 'odd page', says: 'On the next odd page' }] as const
function SectionDialog({ view }: Open): ReactNode {
  const [start, setStart] = useState<(typeof starts)[number]['value']>('next page')
  return <Question title="Begin a new section" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Begin" look="main" onPress={() => { close(view); breakHere(view, 'section', start) }} /></>}><div className="ao-stack"><Chosen says="It begins" value={start} options={starts} onChoose={setStart} /><p className="ao-quiet">A section can have its own paper, margins, columns, header and footer</p></div></Question>
}
function Dialog({ view, name }: Open & { readonly name: DialogName }): ReactNode {
  switch (name) {
    case 'table': return <TableDialog view={view} />
    case 'picture': return <PictureDialog view={view} />
    case 'chart': return <ChartDialog view={view} />
    case 'chartCells': return <ChartCellsDialog view={view} />
    case 'link': return <LinkDialog view={view} />
    case 'numberLink': return <NumberLinkDialog view={view} />
    case 'footnote': return <FootnoteDialog view={view} />
    case 'caption': return <CaptionDialog view={view} />
    case 'publication': return <PublicationDialog view={view} />
    case 'reference': return <ReferenceDialog view={view} />
    case 'contents': return <ContentsDialog view={view} />
    case 'source': return <SourceDialog view={view} />
    case 'special': return <SpecialDialog view={view} />
    case 'section': return <SectionDialog view={view} />
  }
}
export function Dialogs({ view }: Open): ReactNode { const name = usePart(view.followers, 'state', () => view.dialog); return name === undefined ? null : <Dialog key={name} view={view} name={name} /> }
