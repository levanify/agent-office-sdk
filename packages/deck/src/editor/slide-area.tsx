import { Fragment, useState, type ClipboardEvent, type ReactNode } from 'react'
import { LinkCard, Press, WritingField, leavesMenu, usePart, usePartOfFile, wayRound } from '@office/draw/editor'
import { copy, paste } from './copying.ts'
import { run } from './commands.ts'
import type { DeckView } from './deck-view.ts'
import { pressed, pressedWriting } from './slide-keys.ts'
import { SlidePointer } from './slide-pointer.ts'
import type { SlideWriting } from './slide-writing.ts'

interface Open {
  readonly view: DeckView
}
function Writes({ view, writing }: Open & { readonly writing: SlideWriting }): ReactNode {
  const turned = usePart(view.followers, 'frame', () => writing.transform),
    mayWrite = usePart(view.followers, 'state', () => view.canEdit),
    { layer, writer } = writing,
    ink = usePart(view.followers, 'state', () => view.look.text?.colour)
  return (
    <div className="ao-slide-writing" ref={layer} style={{ transform: turned, color: ink }}>
      <WritingField
        writer={writer}
        says="Text"
        mayWrite={mayWrite}
        onKeys={(event) => !leavesMenu(event) && pressedWriting(view, event)}
      />
    </div>
  )
}
function Linked({ view, writing }: Open & { readonly writing: SlideWriting }): ReactNode {
  const link = usePart(view.followers, 'state', () => writing.overLink),
    x = usePart(view.followers, 'frame', () => writing.cardAt?.x),
    y = usePart(view.followers, 'frame', () => writing.cardAt?.y)
  return link === undefined || x === undefined || y === undefined ? null : (
    <LinkCard link={link} at={{ x, y }} onOver={writing.typeOverLink} onKeep={writing.keepLink} />
  )
}
function Keys({ view }: Open): ReactNode {
  const says = usePart(view.followers, 'state', () => view.look.shapes.map((s) => s.name).join(', ')),
    number = usePart(view.followers, 'state', () => view.look.number),
    { keys } = view
  const take = (event: ClipboardEvent, cut: boolean): void => {
    const clip = copy(view, cut)
    if (clip === undefined) return
    event.preventDefault()
    event.clipboardData.setData('text/plain', clip.text)
    event.clipboardData.setData('text/html', clip.html)
  }
  return (
    <textarea
      ref={keys}
      className="ao-slide-keys"
      aria-description={wayRound}
      data-none={says === '' ? 'yes' : undefined}
      aria-label={says === '' ? `Slide ${number}` : says}
      value=""
      rows={1}
      autoComplete="off"
      spellCheck={false}
      onChange={() => undefined}
      onKeyDown={(event) => {
        if (!leavesMenu(event)) pressed(view, event)
      }}
      onCopy={(event) => {
        take(event, false)
      }}
      onCut={(event) => {
        take(event, true)
      }}
      onPaste={(event) => {
        event.preventDefault()
        paste(
          view,
          { text: event.clipboardData.getData('text/plain'), html: event.clipboardData.getData('text/html') },
          [...event.clipboardData.files],
        )
      }}
    />
  )
}
function ReaderCopy({ view }: Open): ReactNode {
  const words = usePart(view.followers, 'state', () => view.facts.words)
  return (
    <ol className="ao-unseen" aria-label="On this slide">
      {words.map((line) => (
        <li key={line.id}>{line.says}</li>
      ))}
    </ol>
  )
}
function NoSlides({ view }: Open): ReactNode {
  const none = usePartOfFile(view.host, (v) => v.reader.slides.length === 0),
    canEdit = usePart(view.followers, 'state', () => view.canEdit)
  return none ? (
    <div className="ao-no-slides">
      <p>This deck has no slides yet</p>
      {canEdit ? (
        <Press
          says="Add the first slide"
          look="main"
          onPress={() => {
            run(view, 'newSlide')
          }}
        />
      ) : null}
    </div>
  ) : null
}
export function SlideArea({ view }: Open): ReactNode {
  const [pointer] = useState(() => new SlidePointer(view)),
    { canvas, marks, scroller, spacer } = view,
    writing = usePart(view.followers, 'state', () => view.writing),
    holds = usePart(view.followers, 'state', () => view.canEdit && view.choice.shapes.length > 0)
  return (
    <div data-round="page" className="ao-slide-area">
      <canvas ref={canvas} className="ao-slide-picture" aria-hidden="true" />
      <canvas ref={marks} className="ao-slide-picture" aria-hidden="true" />
      <div
        ref={scroller}
        className="ao-slide-scroll"
        data-holds={holds ? 'yes' : undefined}
        onScroll={view.ask}
        onPointerDown={pointer.down}
        onMouseDown={pointer.mouseDown}
        onPointerMove={pointer.move}
        onPointerUp={pointer.up}
        onPointerCancel={pointer.lost}
        onLostPointerCapture={pointer.lost}
        onPointerLeave={pointer.left}
        onDoubleClick={pointer.twice}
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
      <Keys view={view} />
      {writing === undefined ? null : (
        <Fragment key={writing.at}>
          <Writes view={view} writing={writing} />
          <Linked view={view} writing={writing} />
        </Fragment>
      )}
      <ReaderCopy view={view} />
      <NoSlides view={view} />
    </div>
  )
}
