import { useState, type ReactNode } from 'react'
import type { Comment } from '@office/draw'
import {
  IconPress,
  inFileOrder,
  Press,
  usePart,
  usePartOfFile,
  useRead,
  type LinkState,
  type PlaceSaid,
} from '@office/draw/editor'
import { anchorHere } from './link-target.ts'
import { Empty, Part, Tick, Writing, type Open } from './panel-fields.tsx'
import { placeInDocument } from './place-in-document.ts'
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
import { short, when } from './said-in-panels.ts'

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
    mine = me === one.by && role !== 'viewer'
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
        <Writing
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
function Thread({
  view,
  comment,
  shown,
}: Open & { readonly comment: Comment & PlaceSaid; readonly shown: boolean }): ReactNode {
  const may = usePartOfFile(view.host, (file) => file.role !== 'viewer')
  return (
    <article className="ao-thread" data-open={comment.open ? 'yes' : 'no'} data-shown={shown ? 'yes' : undefined}>
      <div className="ao-row">
        <button
          type="button"
          className="ao-link-words"
          disabled={comment.gone}
          onClick={() => {
            view.goToPlace(comment.at)
          }}
        >
          {comment.said}
        </button>
        {!may ? null : comment.open ? (
          <IconPress
            says="Close this discussion"
            icon="check"
            onPress={() => {
              view.edit([resolveComment(comment.id, false)], 'Close a discussion')
            }}
          />
        ) : (
          <Press
            says="Open again"
            onPress={() => {
              view.edit([resolveComment(comment.id, true)], 'Open a discussion again')
            }}
          />
        )}
      </div>
      {[comment, ...comment.replies].map((one) => (
        <SaidBy key={one.id} view={view} one={one} />
      ))}
      {comment.open && may ? (
        <Writing
          says="Reply"
          button="Reply"
          off={false}
          onSave={(text) => view.edit([replyToComment(comment.id, text)], 'Reply to a comment')}
        />
      ) : null}
    </article>
  )
}
export function CommentsPanel({ view }: Open): ReactNode {
  const { words, block, picture } = usePart(view.followers, 'state', () => view.lookShown),
    comments = useRead(view.host, ({ reader }) =>
      inFileOrder(reader.margin.comments, (at) => placeInDocument(reader, at)),
    ),
    chosen = usePart(view.followers, 'state', () => view.commentShown),
    [closed, setClosed] = useState(false),
    may = usePartOfFile(view.host, (v) => v.role !== 'viewer'),
    shown = comments
      .filter((c) => c.open || closed || c.id === chosen)
      .toSorted((a, b) => Number(b.id === chosen) - Number(a.id === chosen))
  const on =
    picture !== undefined ? 'this picture' : words.trim() === '' ? 'this paragraph' : `"${short(words.trim())}"`
  return (
    <>
      {may ? (
        <Part title={`Comment on ${on}`}>
          <Writing
            key={`${block} ${words}`}
            says="Write a comment"
            button="Comment"
            off={false}
            onSave={(text) => view.edit([addComment(anchorHere(view), text)], 'Comment')}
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
            <Thread key={c.id} view={view} comment={c} shown={c.id === chosen} />
          ))}
        </div>
      )}
    </>
  )
}
const states: Readonly<Record<LinkState, string>> = {
  current: 'Up to date',
  changed: 'The number has changed',
  gone: 'Its source has no number now',
  not_checked_yet: 'Not checked yet',
  not_visible_to_you: 'You cannot open its file',
}
export function LinksPanel({ view }: Open): ReactNode {
  const links = usePart(view.followers, 'state', () => view.links.all),
    canEdit = usePart(view.followers, 'state', () => view.canEdit),
    old = links.filter((l) => l.state === 'changed')
  return (
    <>
      <Part title="Numbers from spreadsheets">
        <p className="ao-quiet">
          A linked number keeps the number of its spreadsheet, and tells you when that one changes
        </p>
        {canEdit ? (
          <div className="ao-sides">
            <Press
              says="Add a link"
              look="plain"
              off={!view.can('linkTo')}
              onPress={() => {
                view.openDialog('numberLink')
              }}
            />
            {links.length === 0 ? null : (
              <Press
                says={
                  old.length === 0
                    ? 'Update all'
                    : `Update ${old.length === 1 ? 'one number' : `${old.length} numbers`}`
                }
                look={old.length > 0 ? 'main' : 'plain'}
                off={old.length === 0}
                onPress={() => {
                  view.edit([updateLinks('all')], 'Update the links')
                }}
              />
            )}
          </div>
        ) : null}
      </Part>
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
                    view.goToPlace(l.at)
                  }}
                >
                  {l.said}
                </button>
                {canEdit ? (
                  <IconPress
                    says="End this link, and keep the number"
                    icon="close"
                    onPress={() => {
                      view.edit([removeLink(l.id)], 'End a link')
                    }}
                  />
                ) : null}
              </div>
              <p>
                <b>{l.shown === '' ? String(l.value ?? '') : l.shown}</b> <span className="ao-quiet">{l.address}</span>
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
                {l.state === 'changed' && canEdit ? (
                  <Press
                    says="Update"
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
      inFileOrder(reader.margin.sources, (at) => placeInDocument(reader, at)),
    ),
    canEdit = usePart(view.followers, 'state', () => view.canEdit)
  return (
    <>
      <Part title="Sources">
        <p className="ao-quiet">
          Say where a number or a statement comes from. It stays with the words, and is not printed
        </p>
        {canEdit ? (
          <div className="ao-sides">
            <Press
              says="Add a source"
              look="plain"
              off={!view.can('citeSource')}
              onPress={() => {
                view.openDialog('source')
              }}
            />
          </div>
        ) : null}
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
                {canEdit ? (
                  <IconPress
                    says="Remove this source"
                    icon="bin"
                    onPress={() => {
                      view.edit([removeSource(s.id)], 'Remove a source')
                    }}
                  />
                ) : null}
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
