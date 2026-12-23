import { useState, type ReactNode } from 'react'
import { Icon, LinkCard, OtherCarets, Press, WritingField, leavesMenu, usePart } from '@office/draw/editor'
import { readBlockId } from '../model/ids.ts'
import { DeskPointer } from './desk-pointer.ts'
import { pressed } from './doc-keys.ts'
import type { Open } from './panel-fields.tsx'
import { PasteWays } from './paste-ways.tsx'

const whereSaid = { body: 'Document', edge: 'Header or footer', note: 'Footnote' } as const
function Writes({ view }: Open): ReactNode {
  const { where, canEdit, picture, block } = usePart(view.followers, 'state', () => view.lookShown),
    { writer } = view.writing,
    { typeOverLink, keepLink } = view.drafts,
    link = usePart(view.followers, 'state', () => view.drafts.overLink),
    x = usePart(view.followers, 'frame', () => view.writing.cardAt?.x),
    y = usePart(view.followers, 'frame', () => view.writing.cardAt?.y)
  const id = where === 'note' ? readBlockId(block) : undefined
  const isEndnote = usePart(
    view.followers,
    'state',
    () => id !== undefined && view.doc.storyOf(id)?.container.name === 'w:endnotes',
  )
  const target = isEndnote ? 'Endnote' : whereSaid[where]
  return (
    <div className="ao-doc-over" data-picture={picture === undefined ? 'no' : 'yes'}>
      <WritingField
        writer={writer}
        says={picture === undefined ? target : 'Picture'}
        mayWrite={canEdit}
        onKeys={(event) => !leavesMenu(event) && pressed(view, event)}
      />
      {link === undefined || x === undefined || y === undefined ? null : (
        <LinkCard link={link} at={{ x, y }} onOver={typeOverLink} onKeep={keepLink} />
      )}
    </div>
  )
}
function Others({ view }: Open): ReactNode {
  const carets = usePart(view.followers, 'frame', () => view.margin.carets)
  return (
    <div className="ao-doc-over">
      <OtherCarets carets={carets} />
    </div>
  )
}
function Marks({ view }: Open): ReactNode {
  const marks = usePart(view.followers, 'frame', () => view.margin.marks)
  return (
    <div className="ao-doc-over">
      {marks.map((m) => (
        <button
          key={m.key}
          type="button"
          className="ao-margin-mark"
          style={{ transform: `translate(${m.x}px, ${m.y}px)` }}
          title={`${m.by}: ${m.says}`}
          aria-label={m.comments.length === 1 ? `Comment by ${m.by}` : `${m.comments.length} comments`}
          onClick={() => {
            view.showComment(m.comments[0])
          }}
        >
          <Icon name="comment" />
          {m.comments.length > 1 ? m.comments.length : null}
        </button>
      ))}
    </div>
  )
}
function EdgeBar({ view }: Open): ReactNode {
  const { where, canEdit } = usePart(view.followers, 'state', () => view.lookShown)
  return where === 'edge' ? (
    <div className="ao-edge-bar" role="group" aria-label="Header and footer">
      <span>Header and footer</span>
      {canEdit ? (
        <Press
          says="Settings"
          onPress={() => {
            if (view.panel !== 'edges') view.openPanel('edges')
          }}
        />
      ) : null}
      <Press says="Back to the text" look="main" onPress={view.backToBody} />
    </div>
  ) : null
}
export function DeskArea({ view }: Open): ReactNode {
  const [pointer] = useState(() => new DeskPointer(view)),
    { canvas, marks, scroller, spacer } = view
  return (
    <div data-round="page" className="ao-doc-desk">
      <canvas ref={canvas} className="ao-doc-picture" aria-hidden="true" />
      <canvas ref={marks} className="ao-doc-picture" aria-hidden="true" />
      <div
        ref={scroller}
        className="ao-doc-scroll"
        onScroll={view.ask}
        onPointerDown={pointer.grab}
        onMouseDown={pointer.down}
        onPointerMove={pointer.move}
        onPointerUp={pointer.letGo}
        onPointerCancel={pointer.lost}
        onContextMenu={pointer.menu}
        onDragOver={(event) => {
          if (event.dataTransfer.types.includes('Files')) event.preventDefault()
        }}
        onDrop={(event) => {
          event.preventDefault()
          pointer.dropped([...event.dataTransfer.files], event)
        }}
      >
        <div ref={spacer} />
      </div>
      <Others view={view} />
      <Writes view={view} />
      <Marks view={view} />
      <EdgeBar view={view} />
      <PasteWays view={view} />
    </div>
  )
}
