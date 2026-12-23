import { useState, type ReactNode } from 'react'
import type { Comment, Link } from '@office/draw'
import {
  Empty,
  IconPress,
  inFileOrder,
  Part,
  Press,
  Tick,
  usePart,
  usePartOfFile,
  useRead,
  WritingBox,
  type LinkState,
  type PlaceSaid,
} from '@office/draw/editor'
import { LinkedObjects } from './linked-objects.tsx'
import { Jump, type Open } from './panel-fields.tsx'
import { commentTarget, wordsChosen } from './comment-target.ts'
import { commentHome } from '../model/comment-anchor.ts'
import { placeInDeck } from './place-in-deck.ts'
import {
  addComment,
  deleteComment,
  editComment,
  removeLink,
  removeSource,
  replyToComment,
  resolveComment,
  updateLinks,
} from './raw-edits.ts'

const when = (moment: string): string =>
  new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' }).format(new Date(moment))
interface Told {
  readonly id: string
  readonly by: string
  readonly byName: string
  readonly when: string
  readonly text: string
}
function SaidBy({ view, one }: Open & { readonly one: Told }): ReactNode {
  const role = usePartOfFile(view.host, (v) => v.role),
    me = usePartOfFile(view.host, (v) => v.me?.id),
    [changing, setChanging] = useState(false),
    mine = me === one.by
  return (
    <div className="ao-said-by">
      <b>{one.byName}</b>{' '}
      <time className="ao-quiet" dateTime={one.when}>
        {when(one.when)}
      </time>
      <span className="ao-said-keys">
        {mine ? (
          <Press
            says="Change"
            onPress={() => {
              setChanging(!changing)
            }}
          />
        ) : null}
        {mine || role === 'owner' ? (
          <IconPress
            says="Delete"
            icon="bin"
            onPress={() => {
              view.edit([deleteComment(one.id)], 'Delete a comment')
            }}
          />
        ) : null}
      </span>
      {changing ? (
        <WritingBox
          says="Change the comment"
          button="Save"
          initialText={one.text}
          off={false}
          onSave={(text) => {
            const done = view.edit([editComment(one.id, text)], 'Change a comment')
            if (done) setChanging(false)
            return done
          }}
        />
      ) : (
        <p>{one.text}</p>
      )}
    </div>
  )
}
function Thread({ view, comment }: Open & { readonly comment: Comment & PlaceSaid }): ReactNode {
  const may = usePartOfFile(view.host, (file) => file.role !== 'viewer')
  return (
    <article className="ao-thread" data-open={comment.open ? 'yes' : 'no'}>
      <div className="ao-row">
        <button
          type="button"
          className="ao-link-words"
          disabled={comment.gone}
          onClick={() => {
            view.goToPlace(commentHome(view.deck, comment.at))
          }}
        >
          {comment.said}
        </button>
        {comment.open ? (
          <IconPress
            says="Close this discussion"
            icon="check"
            off={!may}
            onPress={() => {
              view.edit([resolveComment(comment.id, false)], 'Close a discussion')
            }}
          />
        ) : (
          <Press
            says="Open again"
            off={!may}
            onPress={() => {
              view.edit([resolveComment(comment.id, true)], 'Open a discussion again')
            }}
          />
        )}
      </div>
      {[comment, ...comment.replies].map((one) => (
        <SaidBy key={one.id} view={view} one={one} />
      ))}
      {comment.open ? (
        <WritingBox
          says="Reply"
          button="Reply"
          off={!may}
          onSave={(text) => view.edit([replyToComment(comment.id, text)], 'Reply to a comment')}
        />
      ) : null}
    </article>
  )
}
export function CommentsPanel({ view }: Open): ReactNode {
  const { slide, shapes } = usePart(view.followers, 'state', () => view.look),
    comments = useRead(view.host, ({ reader }) => inFileOrder(reader.margin.comments, (at) => placeInDeck(reader, at))),
    [closed, setClosed] = useState(false),
    may = usePartOfFile(view.host, (v) => v.role !== 'viewer'),
    [only] = shapes,
    words = usePart(view.followers, 'state', () => wordsChosen(view)),
    shown = comments.filter((c) => c.open || closed),
    on = usePart(view.followers, 'state', () => commentTarget(view, wordsChosen(view)).says)
  const say = (text: string): boolean => {
    const { says, at } = commentTarget(view, wordsChosen(view))
    return view.edit([addComment(at, text)], `Comment on ${says}`)
  }
  return (
    <>
      {may && slide !== '' ? (
        <Part title={`Comment on ${on}`}>
          <WritingBox
            key={`${slide} ${only?.id ?? ''} ${words ?? ''}`}
            says="Write a comment"
            button="Comment"
            off={false}
            onSave={say}
          />
        </Part>
      ) : null}
      {comments.some((c) => !c.open) ? (
        <div className="ao-panel-part">
          <Tick says="Show closed discussions" on={closed} onTurn={setClosed} />
        </div>
      ) : null}
      {shown.length === 0 ? (
        <Empty>No comments yet</Empty>
      ) : (
        <div className="ao-panel-part">
          {shown.map((c) => (
            <Thread key={c.id} view={view} comment={c} />
          ))}
        </div>
      )}
    </>
  )
}
const states: Readonly<Record<LinkState, string>> = {
  current: 'Up to date',
  changed: 'Has changed',
  gone: 'Its source has no number now',
  not_checked_yet: 'Not checked yet',
  not_visible_to_you: 'You cannot open its file',
}
const shownIn = (value: Link['value'], shown: string): string => (shown === '' ? String(value ?? '') : shown)
export function LinksPanel({ view }: Open): ReactNode {
  const links = usePart(view.followers, 'state', () => view.links.all),
    canEdit = usePart(view.followers, 'state', () => view.canEdit),
    old = links.filter((l) => l.state === 'changed')
  return (
    <>
      <Part title="Links to spreadsheets">
        <p className="ao-quiet">
          A linked number or chart keeps the numbers of its spreadsheet, and tells you when they change
        </p>
        <div className="ao-sides">
          <Press
            says="Add a link"
            look="plain"
            off={!canEdit}
            onPress={() => {
              view.openDialog('fileLink')
            }}
          />
          {links.length === 0 ? null : (
            <Press
              says={
                old.length === 0 ? 'Update all' : `Update ${old.length === 1 ? 'one number' : `${old.length} numbers`}`
              }
              look={old.length > 0 ? 'main' : 'plain'}
              off={!canEdit || old.length === 0}
              onPress={() => {
                view.edit([updateLinks('all')], 'Update the links')
              }}
            />
          )}
        </div>
      </Part>
      {links.length > 0 && canEdit && view.can('updateLinks') ? <LinkedObjects view={view} links={links} /> : null}
      {links.length === 0 ? (
        <Empty>Nothing is linked yet</Empty>
      ) : (
        <div className="ao-panel-part ao-list">
          {links.map((l) => (
            <div key={l.id} className="ao-thread" data-state={l.state}>
              <div className="ao-row">
                <button
                  type="button"
                  className="ao-link-words"
                  disabled={l.gone}
                  onClick={() => {
                    view.goToPlace(l.at.split('/t_')[0] ?? l.at)
                  }}
                >
                  {l.said}
                </button>
                <IconPress
                  says="End this link, and keep the number"
                  icon="close"
                  off={!canEdit}
                  onPress={() => {
                    view.edit([removeLink(l.id)], 'End a link')
                  }}
                />
              </div>
              <p>
                <b>{shownIn(l.value, l.shown)}</b> <span className="ao-quiet">{l.address}</span>
              </p>
              <div className="ao-row">
                <span
                  className="ao-said"
                  data-kind={
                    l.state === 'current' ? 'good' : l.state === 'changed' || l.state === 'gone' ? 'warn' : undefined
                  }
                >
                  {states[l.state]}
                </span>
                {l.state === 'changed' ? (
                  <Press
                    says="Update"
                    off={!canEdit}
                    onPress={() => {
                      view.edit([updateLinks([l.id])], 'Update a link')
                    }}
                  />
                ) : null}
                <Press
                  says="Open the file"
                  off={l.state === 'not_visible_to_you'}
                  onPress={() => {
                    view.host.openFile(l.artifact, l.address)
                  }}
                />
              </div>
            </div>
          ))}
        </div>
      )}
    </>
  )
}
export function SourcesPanel({ view }: Open): ReactNode {
  const sources = useRead(view.host, ({ reader }) =>
      inFileOrder(reader.margin.sources, (at) => placeInDeck(reader, at)),
    ),
    { canEdit, shapes } = usePart(view.followers, 'state', () => view.look)
  return (
    <>
      <Part title="New source">
        <p className="ao-quiet">
          Say where a number or a statement comes from. It stays with the shape, and is not shown on the slide
        </p>
        <div className="ao-sides">
          <Press
            says="Add a source"
            look="plain"
            off={!canEdit || shapes.length !== 1}
            onPress={() => {
              view.openDialog('source')
            }}
          />
        </div>
        {shapes.length === 1 ? null : <p className="ao-quiet">Choose one shape first</p>}
      </Part>
      {sources.length === 0 ? (
        <Empty>No sources yet</Empty>
      ) : (
        <div className="ao-panel-part">
          {sources.map((s) => (
            <div key={s.id} className="ao-thread">
              <div className="ao-row">
                <button
                  type="button"
                  className="ao-link-words"
                  disabled={s.gone}
                  onClick={() => {
                    view.goToPlace(s.at)
                  }}
                >
                  {s.said}
                </button>
                <IconPress
                  says="Remove this source"
                  icon="bin"
                  off={!canEdit}
                  onPress={() => {
                    view.edit([removeSource(s.id)], 'Remove a source')
                  }}
                />
              </div>
              {s.web === undefined ? null : (
                <p>
                  <a href={s.web} target="_blank" rel="noreferrer">
                    {s.web}
                  </a>
                </p>
              )}
              {s.upload === undefined ? null : (
                <p>
                  <button
                    type="button"
                    className="ao-link-words"
                    onClick={() => {
                      view.host.openFile(s.upload ?? '', s.page === undefined ? undefined : `page ${s.page}`)
                    }}
                  >
                    An uploaded file
                  </button>
                  {s.page === undefined ? '' : `, page ${s.page}`}
                </p>
              )}
              {s.quote === undefined ? null : <blockquote>{s.quote}</blockquote>}
              {s.note === undefined ? null : <p>{s.note}</p>}
              <time className="ao-quiet" dateTime={s.when}>
                {when(s.when)}
              </time>
            </div>
          ))}
        </div>
      )}
    </>
  )
}
export function Places({
  view,
  list,
}: Open & {
  readonly list: readonly {
    readonly at: string
    readonly slide: number
    readonly title: string
    readonly says: string
  }[]
}): ReactNode {
  return (
    <div className="ao-list">
      {list.map((f, i) => (
        <Jump
          key={`${f.at} ${f.says} ${i + 1}`}
          view={view}
          at={f.at}
          title={f.title}
          says={f.says}
          shown={`Slide ${f.slide}`}
        />
      ))}
    </div>
  )
}
