import { useId, useState, type KeyboardEvent, type ReactNode } from 'react'
import { atLeast, type RawEdit } from '@office/core'
import type { Comment, HasMargin } from '@office/draw'
import { Choice, Menu, Panel, Press, type MenuItem } from '@office/draw/editor'
import type { WorkHost } from '../connection/file-connection.ts'
import { useMoments } from '../hooks/moment.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { commentEdits } from './comment-edits.ts'

type Which = 'open' | 'resolved' | 'all'
interface Writing { readonly label: string; readonly initialText?: string; readonly go: string; readonly onWrite: (text: string) => string | undefined; readonly onLeave?: () => void }
export function CommentsPanel({ host, place, onClose }: { readonly host: WorkHost<HasMargin>; readonly place: string | undefined; readonly onClose: () => void }): ReactNode {
  const { comments, addressOf, role, me } = useStore(host), [which, setWhich] = useState<Which>('open'), [writing, setWriting] = useState<string | undefined>(undefined), [wrong, setWrong] = useState<string | undefined>(undefined)
  const may = (edit: string): boolean => atLeast(role, 'commenter') && (host.canDo?.(edit) ?? true), shown = comments.filter((c) => which === 'all' || c.open === (which === 'open'))
  const send = (edit: RawEdit, says: string): string | undefined => host.edit([edit], says)?.refusal.message
  const act = (edit: RawEdit, says: string): void => { setWrong(send(edit, says)) }
  const itemsFor = (comment: Comment): readonly MenuItem[] => [
    ...may('resolveComment') ? [{ says: comment.open ? 'Mark as resolved' : 'Open it again', icon: 'check' as const, onPress: () => { act(commentEdits.resolve(comment.id, comment.open), comment.open ? 'Resolved a comment' : 'Opened a comment again') } }] : [],
    ...comment.by === me?.id && may('editComment') ? [{ says: 'Change the text', onPress: () => { setWriting(comment.id) } }] : [],
    ...(comment.by === me?.id || role === 'owner') && may('deleteComment') ? [{ says: 'Delete', icon: 'bin' as const, danger: true, lineAbove: true, onPress: () => { act(commentEdits.remove(comment.id), 'Deleted a comment') } }] : [],
  ]
  return <Panel title="Comments" onClose={onClose}>
    {may('addComment') ? <div className="ao-panel-part">{place === undefined ? <p className="ao-hint">Choose a place in the file to comment on it</p> : <Write key={place} label={`Comment on ${place}`} go="Comment" onWrite={(text) => send(commentEdits.add(place, text), `Commented on ${place}`)} />}</div> : null}
    <div className="ao-panel-part ao-which"><Choice says="Which comments" value={which} options={[{ value: 'open', says: 'Open' }, { value: 'resolved', says: 'Resolved' }, { value: 'all', says: 'All' }]} onChoose={setWhich} /><span>{shown.length}</span></div>
    {wrong === undefined ? null : <p className="ao-wrong" role="alert">{wrong}</p>}
    {shown.length === 0 ? <p className="ao-empty">{which === 'open' ? 'No open comments' : 'No comments'}</p> : <ul className="ao-comments">{shown.map((comment) => {
      const address = addressOf(comment.at)
      return <li key={comment.id} data-open={comment.open ? 'yes' : undefined}>
        <header>{address === undefined ? <span className="ao-none">The place is gone</span> : <button type="button" className="ao-place" onClick={() => { host.goTo(address) }}>{address}</button>}{itemsFor(comment).length > 0 ? <Menu says={`More for the comment by ${comment.byName}`} icon="more" items={itemsFor(comment)} /> : null}</header>
        {writing === comment.id ? <Write label="Change the text" initialText={comment.text} go="Save" onWrite={(text) => { const no = send(commentEdits.change(comment.id, text), 'Changed a comment'); if (no === undefined) setWriting(undefined); return no }} onLeave={() => { setWriting(undefined) }} /> : <Remark id={comment.by} by={comment.byName} when={comment.when} text={comment.text} />}
        {comment.replies.map((reply) => <Remark key={reply.id} id={reply.by} by={reply.byName} when={reply.when} text={reply.text} />)}
        {may('replyToComment') && comment.open ? <Reply onWrite={(text) => send(commentEdits.reply(comment.id, text), 'Replied to a comment')} /> : null}
      </li>
    })}</ul>}
  </Panel>
}
function Remark({ id, by, when, text }: { readonly id: string; readonly by: string; readonly when: string; readonly text: string }): ReactNode {
  const moments = useMoments(), known = useStore(useConnection().people), name = known.state === 'ready' ? known.value.people.find((person) => person.id === id)?.name ?? by : by
  return <div className="ao-said-text"><small><b>{name}</b> {moments.ago(when)}</small><p>{text}</p></div>
}
function Reply({ onWrite }: { readonly onWrite: (text: string) => string | undefined }): ReactNode {
  const [open, setOpen] = useState(false)
  return open ? <Write label="Reply" go="Reply" onWrite={(text) => { const no = onWrite(text); if (no === undefined) setOpen(false); return no }} onLeave={() => { setOpen(false) }} /> : <Press says="Reply" onPress={() => { setOpen(true) }} />
}
function Write({ label, initialText, go, onWrite, onLeave }: Writing): ReactNode {
  const [text, setText] = useState(initialText ?? ''), [wrong, setWrong] = useState<string | undefined>(undefined), id = useId(), ready = text.trim() !== ''
  const write = (): void => { if (!ready) return; const no = onWrite(text.trim()); setWrong(no); if (no === undefined) setText('') }
  const press = (event: KeyboardEvent): void => { if (event.key === 'Enter' && (event.metaKey || event.ctrlKey)) { event.preventDefault(); write() } else if (event.key === 'Escape' && onLeave !== undefined) { event.stopPropagation(); onLeave() } }
  return <div className="ao-write"><label htmlFor={id}>{label}</label><textarea id={id} className="ao-input" rows={2} value={text} maxLength={10_000} onChange={(event) => { setText(event.currentTarget.value) }} onKeyDown={press} />{wrong === undefined ? null : <p className="ao-wrong" role="alert">{wrong}</p>}
    <div className="ao-write-buttons">{onLeave === undefined ? null : <Press says="Cancel" onPress={onLeave} />}<Press says={go} look="plain" off={!ready} onPress={write} /></div></div>
}
