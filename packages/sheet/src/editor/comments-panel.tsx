import { useState, type ReactNode } from 'react'
import { IconPress, Press, usePart, usePartOfFile, useRead } from '@office/draw/editor'
import type { Comment } from '@office/draw'
import { columnLetters, quotedSheet } from '../model/address.ts'
import { Empty, Part, Tick, type Open } from './panel-fields.tsx'
import { addComment, deleteComment, replyToComment, resolveComment, setNote } from './raw-edits.ts'
import { spotKey } from './sheet-marks.ts'

const when = (moment: string): string => new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' }).format(new Date(moment))
function Writing({ says, button, initialText, off, onSave }: { readonly says: string; readonly button: string; readonly initialText?: string; readonly off: boolean; readonly onSave: (text: string) => boolean }): ReactNode {
  const [text, setText] = useState(initialText ?? ''), save = (): void => { if (text.trim() !== '' && onSave(text.trim())) setText(initialText === undefined ? '' : text.trim()) }
  return <div className="ao-writing"><textarea className="ao-input" rows={2} aria-label={says} placeholder={says} value={text} disabled={off} onChange={(event) => { setText(event.currentTarget.value) }} onKeyDown={(event) => { if (event.key === 'Enter' && (event.metaKey || event.ctrlKey)) { event.preventDefault(); save() } }} />
    {text.trim() === (initialText ?? '') ? null : <div className="ao-panel-buttons"><Press says={button} look="main" off={off} onPress={save} /></div>}</div>
}
function Thread({ view, comment }: Open & { readonly comment: Comment }): ReactNode {
  const { role, me, place } = useRead(view.host, (file) => ({ role: file.role, me: file.me, place: file.reader.addressOf(comment.at) })), may = role !== 'viewer', mine = (by: string): boolean => role === 'owner' || me?.id === by
  return <article className="ao-thread" data-open={comment.open ? 'yes' : 'no'}>
    <div className="ao-row"><button type="button" className="ao-link-words" disabled={place === undefined} onClick={() => { view.goToPlace(comment.at) }}>{place ?? 'Its cell is gone'}</button>{comment.open ? <IconPress says="Close this discussion" icon="check" off={!may} onPress={() => { view.edit([resolveComment(comment.id, false)], 'Close a discussion') }} /> : <Press says="Open again" off={!may} onPress={() => { view.edit([resolveComment(comment.id, true)], 'Open a discussion again') }} />}</div>
    {[comment, ...comment.replies].map((one) => <div key={one.id} className="ao-said-by"><b>{one.byName}</b> <time className="ao-quiet" dateTime={one.when}>{when(one.when)}</time>{mine(one.by) ? <IconPress says="Delete" icon="bin" onPress={() => { view.edit([deleteComment(one.id)], 'Delete a comment') }} /> : null}<p>{one.text}</p></div>)}
    {comment.open ? <Writing says="Reply" button="Reply" off={!may} onSave={(text) => view.edit([replyToComment(comment.id, text)], 'Reply to a comment')} /> : null}
  </article>
}
export function CommentsPanel({ view }: Open): ReactNode {
  const { address, canEdit, sheet, sheetName, choice: { active } } = usePart(view.followers, 'state', () => view.look), comments = usePartOfFile(view.host, (v) => v.reader.margin.comments), [closed, setClosed] = useState(false), here = `${quotedSheet(sheetName)}!${address}`, note = useRead(view.host, () => view.measured().marks.notes.get(spotKey(active.row, active.column))), may = usePartOfFile(view.host, (v) => v.role !== 'viewer')
  const shown = comments.filter((c) => c.open || closed), key = `${sheet} ${columnLetters(active.column)}${active.row}`
  return <>
    {view.can('addComment') ? <Part title={`Comment on ${address}`}><Writing key={key} says="Write a comment" button="Comment" off={!may} onSave={(text) => view.edit([addComment(here, text)], `Comment on ${address}`)} /></Part> : null}
    <Part title={note === undefined ? `Note on ${address}` : `Note on ${address}${note.by === '' ? '' : `, by ${note.by}`}`}>
      <Writing key={`${key} ${note?.text ?? ''}`} says="Write a note" button={note === undefined ? 'Add the note' : 'Save the note'} initialText={note?.text ?? ''} off={!canEdit} onSave={(text) => view.edit([setNote(here, text)], `Note on ${address}`)} />
      {note === undefined ? <p className="ao-quiet">A note is plain text that Excel shows on the cell. Nobody can reply to it</p> : <Press says="Delete the note" look="plain" off={!canEdit} onPress={() => { view.edit([setNote(here, null)], `Delete the note on ${address}`) }} />}
    </Part>
    {comments.some((c) => !c.open) ? <div className="ao-panel-part"><Tick says="Show closed discussions" on={closed} onTurn={setClosed} /></div> : null}
    {shown.length === 0 ? <Empty>No comments yet</Empty> : <div className="ao-panel-part">{shown.map((c) => <Thread key={c.id} view={view} comment={c} />)}</div>}
  </>
}
