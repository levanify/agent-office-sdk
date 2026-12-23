import { useState, type ReactNode } from 'react'
import type { Comment } from '@office/draw'
import { IconPress, inFileOrder, Press, usePart, usePartOfFile, useRead, type LinkState, type PlaceSaid } from '@office/draw/editor'
import { trackedChanges } from '../model/change-list.ts'
import { anchorHere, wordsHere } from './link-target.ts'
import { Chosen, Empty, Part, Tick, Writing, type Open } from './panel-fields.tsx'
import { placeInDocument } from './place-in-document.ts'
import { addComment, deleteComment, editComment, removeLink, removeSource, replyToComment, resolveComment, reviewChanges, setText, setTextStyle, updateLinks } from './raw-edits.ts'

const when = (moment: string): string => { const at = new Date(moment); return Number.isNaN(at.getTime()) ? '' : new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' }).format(at) }
const short = (text: string): string => (text.length > 60 ? `${text.slice(0, 58)}...` : text)
interface Told { readonly id: string; readonly by: string; readonly byName: string; readonly when: string; readonly text: string }
function SaidBy({ view, one }: Open & { readonly one: Told }): ReactNode {
  const role = usePartOfFile(view.host, (v) => v.role), me = usePartOfFile(view.host, (v) => v.me?.id), [changing, setChanging] = useState(false), mine = me === one.by && role !== 'viewer'
  return <div className="ao-said-by"><b>{one.byName}</b> <time className="ao-quiet" dateTime={one.when}>{when(one.when)}</time>
    <span className="ao-said-keys">{mine ? <Press says="Change" onPress={() => { setChanging(!changing) }} /> : null}{mine || role === 'owner' ? <IconPress says="Delete" icon="bin" onPress={() => { view.edit([deleteComment(one.id)], 'Delete a comment') }} /> : null}</span>
    {changing ? <Writing says="Change the comment" button="Save" initialText={one.text} off={false} onSave={(text) => { const done = view.edit([editComment(one.id, text)], 'Change a comment'); if (done) setChanging(false); return done }} /> : <p>{one.text}</p>}
  </div>
}
function Thread({ view, comment, shown }: Open & { readonly comment: Comment & PlaceSaid; readonly shown: boolean }): ReactNode {
  const may = usePartOfFile(view.host, (file) => file.role !== 'viewer')
  return <article className="ao-thread" data-open={comment.open ? 'yes' : 'no'} data-shown={shown ? 'yes' : undefined}>
    <div className="ao-row"><button type="button" className="ao-link-words" disabled={comment.gone} onClick={() => { view.goToPlace(comment.at) }}>{comment.said}</button>{!may ? null : comment.open ? <IconPress says="Close this discussion" icon="check" onPress={() => { view.edit([resolveComment(comment.id, false)], 'Close a discussion') }} /> : <Press says="Open again" onPress={() => { view.edit([resolveComment(comment.id, true)], 'Open a discussion again') }} />}</div>
    {[comment, ...comment.replies].map((one) => <SaidBy key={one.id} view={view} one={one} />)}
    {comment.open && may ? <Writing says="Reply" button="Reply" off={false} onSave={(text) => view.edit([replyToComment(comment.id, text)], 'Reply to a comment')} /> : null}
  </article>
}
export function CommentsPanel({ view }: Open): ReactNode {
  const { words, block, picture } = usePart(view.followers, 'state', () => view.lookShown), comments = useRead(view.host, ({ reader }) => inFileOrder(reader.margin.comments, (at) => placeInDocument(reader, at))), chosen = usePart(view.followers, 'state', () => view.commentShown), [closed, setClosed] = useState(false), may = usePartOfFile(view.host, (v) => v.role !== 'viewer'), shown = comments.filter((c) => c.open || closed || c.id === chosen).toSorted((a, b) => Number(b.id === chosen) - Number(a.id === chosen))
  const on = picture !== undefined ? 'this picture' : words.trim() === '' ? 'this paragraph' : `"${short(words.trim())}"`
  return <>
    {may ? <Part title={`Comment on ${on}`}><Writing key={`${block} ${words}`} says="Write a comment" button="Comment" off={false} onSave={(text) => view.edit([addComment(anchorHere(view), text)], 'Comment')} /></Part> : null}
    {comments.some((c) => !c.open) ? <div className="ao-panel-part"><Tick says="Show closed discussions" on={closed} onTurn={setClosed} /></div> : null}
    {shown.length === 0 ? <Empty>No comments yet</Empty> : <div className="ao-panel-part">{shown.map((c) => <Thread key={c.id} view={view} comment={c} shown={c.id === chosen} />)}</div>}
  </>
}
const states: Readonly<Record<LinkState, string>> = { current: 'Up to date', changed: 'The number has changed', gone: 'Its source has no number now', not_checked_yet: 'Not checked yet', not_visible_to_you: 'You cannot open its file' }
export function LinksPanel({ view }: Open): ReactNode {
  const links = usePart(view.followers, 'state', () => view.links.all), canEdit = usePart(view.followers, 'state', () => view.canEdit), old = links.filter((l) => l.state === 'changed')
  return <>
    <Part title="Numbers from spreadsheets">
      <p className="ao-quiet">A linked number keeps the number of its spreadsheet, and tells you when that one changes</p>
      {canEdit ? <div className="ao-sides"><Press says="Add a link" look="plain" off={!view.can('linkTo')} onPress={() => { view.openDialog('numberLink') }} />{links.length === 0 ? null : <Press says={old.length === 0 ? 'Update all' : `Update ${old.length === 1 ? 'one number' : `${old.length} numbers`}`} look={old.length > 0 ? 'main' : 'plain'} off={old.length === 0} onPress={() => { view.edit([updateLinks('all')], 'Update the links') }} />}</div> : null}
    </Part>
    {links.length === 0 ? <Empty>Nothing is linked yet</Empty> : <div className="ao-panel-part ao-list">{links.map((l) => <div key={l.id} className="ao-thread" data-state={l.state}>
      <div className="ao-row"><button type="button" className="ao-link-words" disabled={l.gone} onClick={() => { view.goToPlace(l.at) }}>{l.said}</button>{canEdit ? <IconPress says="End this link, and keep the number" icon="close" onPress={() => { view.edit([removeLink(l.id)], 'End a link') }} /> : null}</div>
      <p><b>{l.shown === '' ? String(l.value ?? '') : l.shown}</b> <span className="ao-quiet">{l.address}</span></p>
      <div className="ao-row"><span className="ao-said" data-kind={l.state === 'current' ? 'good' : l.state === 'changed' || l.state === 'gone' ? 'warn' : undefined}>{states[l.state]}</span>{l.state === 'changed' && canEdit ? <Press says="Update" onPress={() => { view.edit([updateLinks([l.id])], 'Update a link') }} /> : null}<Press says="Open the file" off={l.state === 'not_visible_to_you'} onPress={() => { view.host.openFile(l.artifact, l.address) }} /></div>
    </div>)}</div>}
  </>
}
export function SourcesPanel({ view }: Open): ReactNode {
  const sources = useRead(view.host, ({ reader }) => inFileOrder(reader.margin.sources, (at) => placeInDocument(reader, at))), canEdit = usePart(view.followers, 'state', () => view.canEdit)
  return <>
    <Part title="Sources"><p className="ao-quiet">Say where a number or a statement comes from. It stays with the words, and is not printed</p>{canEdit ? <div className="ao-sides"><Press says="Add a source" look="plain" off={!view.can('citeSource')} onPress={() => { view.openDialog('source') }} /></div> : null}</Part>
    {sources.length === 0 ? <Empty>No sources yet</Empty> : <div className="ao-panel-part">{sources.map((s) => <div key={s.id} className="ao-thread">
      <div className="ao-row"><button type="button" className="ao-link-words" disabled={s.gone} onClick={() => { view.goToPlace(s.at) }}>{s.said}</button>{canEdit ? <IconPress says="Remove this source" icon="bin" onPress={() => { view.edit([removeSource(s.id)], 'Remove a source') }} /> : null}</div>
      {s.web === undefined ? null : <p><a href={s.web} target="_blank" rel="noreferrer">{s.web}</a></p>}{s.upload === undefined ? null : <p><button type="button" className="ao-link-words" onClick={() => { view.host.openFile(s.upload ?? '', s.page === undefined ? undefined : `page ${s.page}`) }}>An uploaded file</button>{s.page === undefined ? '' : `, page ${s.page}`}</p>}
      {s.quote === undefined ? null : <blockquote>{s.quote}</blockquote>}{s.note === undefined ? null : <p>{s.note}</p>}<time className="ao-quiet" dateTime={s.when}>{when(s.when)}</time>
    </div>)}</div>}
  </>
}
const kinds = { insert: 'Added', delete: 'Deleted', 'move-from': 'Moved away', 'move-to': 'Moved here', format: 'New look' } as const, everyone = 'Everyone', most = 150
export function ChangesPanel({ view }: Open): ReactNode {
  const all = useRead(view.host, ({ reader }) => trackedChanges(reader).map(({ number, kind, by, when: at, block, text }) => ({ number, kind, by, at, block: String(block), text }))), canEdit = usePart(view.followers, 'state', () => view.canEdit), [by, setBy] = useState<string>(everyone)
  const authors = [...new Set(all.map((c) => c.by))], author = authors.includes(by) ? by : everyone, shown = all.filter((c) => author === everyone || c.by === author), every = (accept: boolean): void => { view.edit([reviewChanges('all', accept, author === everyone ? undefined : author)], accept ? 'Accept the changes' : 'Refuse the changes') }
  const chosen = usePart(view.followers, 'state', () => JSON.stringify([view.over, wordsHere(view, false).words]))
  const selected = usePart(view.followers, 'state', () => { const { from, to } = wordsHere(view, false); return from !== to })
  const oneParagraph = usePart(view.followers, 'state', () => view.over.from.block === view.over.to.block)
  const propose = (text: string): boolean => { const { block, from, to } = wordsHere(view, false); return view.edit([setText(block, text, { from, to }, true)], 'Suggest a change') }
  const suggestStyle = (style: { readonly bold: true } | { readonly italic: true }): void => {
    const { block, from, to } = wordsHere(view, false)
    view.edit([setTextStyle(block, style, { from, to }, undefined, true)], 'Suggest formatting')
  }
  const compose = !canEdit ? null : <Part title="Suggest a change">
    {!oneParagraph ? <p>Select text in one paragraph</p> : <>
      <Writing key={chosen} says={selected ? 'Replacement text' : 'Text to insert'} button={selected ? 'Suggest replacement' : 'Suggest insertion'} off={false} onSave={propose} />
      {selected ? <div className="ao-row">
        <Press says="Suggest bold" look="plain" onPress={() => { suggestStyle({ bold: true }) }} />
        <Press says="Suggest italics" look="plain" onPress={() => { suggestStyle({ italic: true }) }} />
      </div> : null}
      {selected ? <Press says="Suggest deletion"  look="plain" onPress={() => { propose('') }} /> : null}
    </>}
  </Part>
  if (all.length === 0) return <>{compose}<Empty>No tracked changes in this document</Empty></>
  return <>
    {compose}
    <Part title={all.length === 1 ? 'One tracked change' : `${all.length} tracked changes`}><p className="ao-quiet">The text shows the document as if they were accepted</p>
      {authors.length > 1 ? <Chosen says="By" value={author} options={[everyone, ...authors].map((value) => ({ value, says: value === '' ? 'Somebody' : value }))} onChoose={setBy} /> : null}
      {canEdit ? <div className="ao-sides"><Press says="Accept all" look="main" onPress={() => { every(true) }} /><Press says="Refuse all" look="plain" onPress={() => { every(false) }} /></div> : null}</Part>
    <div className="ao-panel-part">{shown.slice(0, most).map((c) => <div key={`${c.number} ${c.block} ${c.text.slice(0, 20)}`} className="ao-thread" data-change={c.kind}>
      <div className="ao-row"><button type="button" className="ao-link-words" onClick={() => { view.goToPlace(c.block) }}>{kinds[c.kind]}</button>{canEdit ? <><IconPress says="Accept" icon="check" onPress={() => { view.edit([reviewChanges([`change ${c.number}`], true)], 'Accept a change') }} /><IconPress says="Refuse" icon="close" onPress={() => { view.edit([reviewChanges([`change ${c.number}`], false)], 'Refuse a change') }} /></> : null}</div>
      {c.text.trim() === '' ? null : <p>{short(c.text.trim())}</p>}<span className="ao-quiet">{[c.by, when(c.at)].filter((x) => x !== '').join(', ')}</span>
    </div>)}{shown.length > most ? <p className="ao-quiet">These are the first {most}</p> : null}</div>
  </>
}
