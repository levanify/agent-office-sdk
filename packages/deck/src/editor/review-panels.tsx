import { useState, type ReactNode } from 'react'
import type { Comment, Link } from '@office/draw'
import { Empty, IconPress, Part, Press, Tick, usePart, usePartOfFile, useRead, WritingBox } from '@office/draw/editor'
import { addressOf } from '../model/address.ts'
import { Jump, type Open } from './panel-fields.tsx'
import { addComment, deleteComment, editComment, removeLink, removeSource, replyToComment, resolveComment, updateLinks } from './raw-edits.ts'

const when = (moment: string): string => new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' }).format(new Date(moment))
interface Told { readonly id: string; readonly by: string; readonly byName: string; readonly when: string; readonly text: string }
function SaidBy({ view, one }: Open & { readonly one: Told }): ReactNode {
  const role = usePartOfFile(view.host, (v) => v.role), me = usePartOfFile(view.host, (v) => v.me?.id), [changing, setChanging] = useState(false), mine = me === one.by
  return <div className="ao-said-by"><b>{one.byName}</b> <time className="ao-quiet" dateTime={one.when}>{when(one.when)}</time>
    <span className="ao-said-keys">{mine ? <Press says="Change" onPress={() => { setChanging(!changing) }} /> : null}{mine || role === 'owner' ? <IconPress says="Delete" icon="bin" onPress={() => { view.edit([deleteComment(one.id)], 'Delete a comment') }} /> : null}</span>
    {changing ? <WritingBox says="Change the comment" button="Save" initialText={one.text} off={false} onSave={(text) => { const done = view.edit([editComment(one.id, text)], 'Change a comment'); if (done) setChanging(false); return done }} /> : <p>{one.text}</p>}
  </div>
}
function Thread({ view, comment }: Open & { readonly comment: Comment }): ReactNode {
  const { role, place } = useRead(view.host, (file) => ({ role: file.role, place: addressOf(file.reader, comment.at) })), may = role !== 'viewer'
  return <article className="ao-thread" data-open={comment.open ? 'yes' : 'no'}>
    <div className="ao-row"><button type="button" className="ao-link-words" disabled={place === undefined} onClick={() => { view.goToPlace(comment.at) }}>{place ?? 'Its place is gone'}</button>{comment.open ? <IconPress says="Close this discussion" icon="check" off={!may} onPress={() => { view.edit([resolveComment(comment.id, false)], 'Close a discussion') }} /> : <Press says="Open again" off={!may} onPress={() => { view.edit([resolveComment(comment.id, true)], 'Open a discussion again') }} />}</div>
    {[comment, ...comment.replies].map((one) => <SaidBy key={one.id} view={view} one={one} />)}
    {comment.open ? <WritingBox says="Reply" button="Reply" off={!may} onSave={(text) => view.edit([replyToComment(comment.id, text)], 'Reply to a comment')} /> : null}
  </article>
}
export function CommentsPanel({ view }: Open): ReactNode {
  const { number, slide, shapes } = usePart(view.followers, 'state', () => view.look), comments = usePartOfFile(view.host, (v) => v.reader.margin.comments), [closed, setClosed] = useState(false), may = usePartOfFile(view.host, (v) => v.role !== 'viewer'), [only] = shapes, shown = comments.filter((c) => c.open || closed), on = only === undefined || shapes.length > 1 ? `slide ${number}` : only.name
  const say = (text: string): boolean => view.edit([addComment(only === undefined || shapes.length > 1 ? view.choice.slide : view.addressOf(only.id), text)], `Comment on ${on}`)
  return <>
    {may && slide !== '' ? <Part title={`Comment on ${on}`}><WritingBox key={`${slide} ${only?.id ?? ''}`} says="Write a comment" button="Comment" off={false} onSave={say} /></Part> : null}
    {comments.some((c) => !c.open) ? <div className="ao-panel-part"><Tick says="Show closed discussions" on={closed} onTurn={setClosed} /></div> : null}
    {shown.length === 0 ? <Empty>No comments yet</Empty> : <div className="ao-panel-part">{shown.map((c) => <Thread key={c.id} view={view} comment={c} />)}</div>}
  </>
}
const states: Readonly<Record<Link['state'], string>> = { current: 'Up to date', changed: 'The number has changed', gone: 'Its source is gone', not_checked_yet: 'Not checked yet' }
const shownIn = (value: Link['value'], shown: string): string => (shown === '' ? String(value ?? '') : shown)
export function LinksPanel({ view }: Open): ReactNode {
  const links = useRead(view.host, ({ reader }) => reader.margin.links.map((l) => ({ ...l, place: addressOf(reader, l.at) ?? 'Its place is gone' }))), canEdit = usePart(view.followers, 'state', () => view.canEdit), old = links.filter((l) => l.state === 'changed'), texts = old.filter((l) => l.at.includes('/t_')), charts = old.filter((l) => !l.at.includes('/t_'))
  return <>
    <Part title="Links to spreadsheets">
      <p className="ao-quiet">A linked number keeps the number of its spreadsheet, and tells you when that one changes</p>
      <div className="ao-sides"><Press says="Add a link" look="plain" off={!canEdit} onPress={() => { view.openDialog('fileLink') }} />{links.length === 0 ? null : <Press says={old.length === 0 ? 'Update all' : `Update ${texts.length === 1 ? 'one number' : `${texts.length} numbers`}`} look={texts.length > 0 ? 'main' : 'plain'} off={!canEdit || texts.length === 0} onPress={() => { view.edit([updateLinks('all')], 'Update the links') }} />}</div>
      {charts.length === 0 ? null : <p className="ao-quiet">A chart takes new numbers when you choose its cells again, under Numbers</p>}
    </Part>
    {links.length === 0 ? <Empty>Nothing is linked yet</Empty> : <div className="ao-panel-part ao-list">{links.map((l) => <div key={l.id} className="ao-thread" data-state={l.state}>
      <div className="ao-row"><button type="button" className="ao-link-words" onClick={() => { view.goToPlace(l.at.split('/t_')[0] ?? l.at) }}>{l.place}</button><IconPress says="End this link, and keep the number" icon="close" off={!canEdit} onPress={() => { view.edit([removeLink(l.id)], 'End a link') }} /></div>
      <p><b>{shownIn(l.value, l.shown)}</b> <span className="ao-quiet">{l.address}</span></p>
      <div className="ao-row"><span className="ao-said" data-kind={l.state === 'current' ? 'good' : l.state === 'not_checked_yet' ? undefined : 'warn'}>{states[l.state]}</span>{l.state === 'changed' && l.at.includes('/t_') ? <Press says="Update" off={!canEdit} onPress={() => { view.edit([updateLinks([l.id])], 'Update a link') }} /> : null}<Press says="Open the file" onPress={() => { view.host.openFile(l.artifact, l.address) }} /></div>
    </div>)}</div>}
  </>
}
export function SourcesPanel({ view }: Open): ReactNode {
  const sources = useRead(view.host, ({ reader }) => reader.margin.sources.map((s) => ({ ...s, place: addressOf(reader, s.at) ?? 'Its place is gone' }))), { canEdit, shapes } = usePart(view.followers, 'state', () => view.look)
  return <>
    <Part title="New source"><p className="ao-quiet">Say where a number or a statement comes from. It stays with the shape, and is not shown on the slide</p><div className="ao-sides"><Press says="Add a source" look="plain" off={!canEdit || shapes.length !== 1} onPress={() => { view.openDialog('source') }} /></div>{shapes.length === 1 ? null : <p className="ao-quiet">Choose one shape first</p>}</Part>
    {sources.length === 0 ? <Empty>No sources yet</Empty> : <div className="ao-panel-part">{sources.map((s) => <div key={s.id} className="ao-thread">
      <div className="ao-row"><button type="button" className="ao-link-words" onClick={() => { view.goToPlace(s.at) }}>{s.place}</button><IconPress says="Remove this source" icon="bin" off={!canEdit} onPress={() => { view.edit([removeSource(s.id)], 'Remove a source') }} /></div>
      {s.web === undefined ? null : <p><a href={s.web} target="_blank" rel="noreferrer">{s.web}</a></p>}{s.upload === undefined ? null : <p><button type="button" className="ao-link-words" onClick={() => { view.host.openFile(s.upload ?? '') }}>An uploaded file</button>{s.page === undefined ? '' : `, page ${s.page}`}</p>}
      {s.quote === undefined ? null : <blockquote>{s.quote}</blockquote>}{s.note === undefined ? null : <p>{s.note}</p>}<time className="ao-quiet" dateTime={s.when}>{when(s.when)}</time>
    </div>)}</div>}
  </>
}
export function Places({ view, list }: Open & { readonly list: readonly { readonly at: string; readonly slide: number; readonly title: string; readonly says: string }[] }): ReactNode {
  return <div className="ao-list">{list.map((f, i) => <Jump key={`${f.at} ${f.says} ${i + 1}`} view={view} at={f.at} title={f.title} says={f.says} shown={`Slide ${f.slide}`} />)}</div>
}
