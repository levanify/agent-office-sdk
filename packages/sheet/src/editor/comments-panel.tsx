import { useState, type ReactNode } from 'react'
import { Empty, IconPress, inFileOrder, Part, Press, Tick, usePart, usePartOfFile, useRead, WritingBox } from '@office/draw/editor'
import type { Comment } from '@office/draw'
import { columnLetters, quotedSheet } from '../model/address.ts'
import { orderOfPlace } from './choice-keys.ts'
import { isStill, type Open } from './panel-fields.tsx'
import { addComment, deleteComment, editComment, replyToComment, resolveComment, setNote } from './raw-edits.ts'
import { spotKey } from './sheet-marks.ts'

const when = (moment: string): string => new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' }).format(new Date(moment))
interface Told { readonly id: string; readonly by: string; readonly byName: string; readonly when: string; readonly text: string }
function SaidBy({ view, one }: Open & { readonly one: Told }): ReactNode {
  const role = usePartOfFile(view.host, (v) => v.role), me = usePartOfFile(view.host, (v) => v.me?.id), [changing, setChanging] = useState(false), mine = me === one.by, save = (text: string): boolean => { const done = view.edit([editComment(one.id, text)], 'Change a comment'); if (done) setChanging(false); return done }
  return <div className="ao-said-by"><b>{one.byName}</b> <time className="ao-quiet" dateTime={one.when}>{when(one.when)}</time><span className="ao-said-keys">{mine ? <IconPress says="Change" icon="settings" onPress={() => { setChanging(!changing) }} /> : null}{mine || role === 'owner' ? <IconPress says="Delete" icon="bin" onPress={() => { view.edit([deleteComment(one.id)], 'Delete a comment') }} /> : null}</span>
    {changing ? <WritingBox says="Change the comment" button="Save" initialText={one.text} off={false} onSave={save} /> : <p>{one.text}</p>}</div>
}
function Thread({ view, comment }: Open & { readonly comment: Comment }): ReactNode {
  const { role, place } = useRead(view.host, (file) => ({ role: file.role, place: file.reader.addressOf(comment.at) })), may = role !== 'viewer'
  return <article className="ao-thread" data-open={comment.open ? 'yes' : 'no'}>
    <div className="ao-row"><button type="button" className="ao-link-words" disabled={place === undefined} onClick={() => { view.goToPlace(comment.at) }}>{place ?? 'Its cell is gone'}</button>{comment.open ? <IconPress says="Close this discussion" icon="check" off={!may} onPress={() => { view.edit([resolveComment(comment.id, false)], 'Close a discussion') }} /> : <Press says="Open again" off={!may} onPress={() => { view.edit([resolveComment(comment.id, true)], 'Open a discussion again') }} />}</div>
    {[comment, ...comment.replies].map((one) => <SaidBy key={one.id} view={view} one={one} />)}
    {comment.open ? <WritingBox says="Reply" button="Reply" off={!may} onSave={(text) => view.edit([replyToComment(comment.id, text)], 'Reply to a comment')} /> : null}
  </article>
}
export function CommentsPanel({ view }: Open): ReactNode {
  const { address, canEdit, sheet, sheetName, choice: { active } } = usePart(view.followers, 'state', () => view.look), comments = useRead(view.host, ({ reader }) => inFileOrder(reader.margin.comments, (at) => orderOfPlace(reader, at))), [closed, setClosed] = useState(false), here = `${quotedSheet(sheetName)}!${address}`, note = useRead(view.host, () => view.measured().marks.notes.get(spotKey(active.row, active.column))), may = usePartOfFile(view.host, (v) => v.role !== 'viewer')
  const shown = comments.filter((c) => c.open || closed), key = `${sheet} ${columnLetters(active.column)}${active.row}`
  return <>
    {view.can('addComment') ? <Part title={`Comment on ${address}`}><WritingBox key={key} says="Write a comment" button="Comment" off={!may} onSave={(text) => view.edit([addComment(here, text)], `Comment on ${address}`)} /></Part> : null}
    <Part title={note === undefined ? `Note on ${address}` : `Note on ${address}${note.by === '' ? '' : `, by ${note.by}`}`}>
      <WritingBox key={`${key} note`} says="Write a note" button={note === undefined ? 'Add the note' : 'Save the note'} initialText={note?.text ?? ''} off={!canEdit} onSave={(text, was) => isStill(view, `Note on ${address}`, was, note?.text) && view.edit([setNote(here, text)], `Note on ${address}`)} />
      {note === undefined ? <p className="ao-quiet">A note is plain text that Excel shows on the cell. Nobody can reply to it</p> : <Press says="Delete the note" look="plain" off={!canEdit} onPress={() => { view.edit([setNote(here, null)], `Delete the note on ${address}`) }} />}
    </Part>
    {comments.some((c) => !c.open) ? <div className="ao-panel-part"><Tick says="Show closed discussions" on={closed} onTurn={setClosed} /></div> : null}
    {shown.length === 0 ? <Empty>No comments yet</Empty> : <div className="ao-panel-part">{shown.map((c) => <Thread key={c.id} view={view} comment={c} />)}</div>}
  </>
}
