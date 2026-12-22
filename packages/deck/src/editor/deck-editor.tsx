import { useId, useState, type ComponentType, type ReactNode } from 'react'
import type { FileHost } from '@office/core'
import type { FontBook } from '@office/draw'
import { goRound, QuestionRoom, type SheetFrameInput } from '@office/draw/editor'
import type { DeckReader } from '../model/deck.ts'
import { ContextMenus } from './context-menus.tsx'
import { DeckView } from './deck-view.ts'
import { Dialogs } from './dialogs.tsx'
import { LinkedSheet } from './linked-sheet.tsx'
import { NotesBox } from './notes-box.tsx'
import { Panels } from './panels.tsx'
import { PasteWays } from './paste-ways.tsx'
import { beginShow, Presenter, type Showing } from './presenter.tsx'
import { PresentationSession } from './presentation-session.ts'
import { Present } from './present.tsx'
import { Questions } from './questions-shown.tsx'
import { SlideArea } from './slide-area.tsx'
import { SlidePaint } from './slide-paint.ts'
import { SlideStrip } from './slide-strip.tsx'
import { StatusLine } from './status-line.tsx'
import { Toolbar } from './toolbar.tsx'

export interface DeckEditorInput {
  readonly host: FileHost<DeckReader>
  readonly fonts: FontBook
  readonly place?: string
  readonly presentation?: PresentationSession
  readonly sheet?: ComponentType<SheetFrameInput>
}
function Opened({ host, fonts, place, presentation, sheet }: DeckEditorInput): ReactNode {
  const [local] = useState(() => new PresentationSession()),
    session = presentation ?? local,
    [show, update] = useState<Showing>()
  const [view] = useState(() => new DeckView(host, fonts, new SlidePaint(), place)),
    id = useId(),
    { root } = view
  return (
    <div
      ref={root}
      className="ao ao-deck"
      onKeyDown={(event) => {
        goRound(event, view.takeKeys)
      }}
    >
      <Toolbar
        view={view}
        onPresent={() => {
          beginShow(view, session, update)
        }}
      />
      {show === undefined ? null : <Presenter view={view} session={session} show={show} />}
      <div className="ao-deck-middle">
        <SlideStrip view={view} id={id} />
        <div className="ao-desk">
          {sheet === undefined ? null : <LinkedSheet view={view} Sheet={sheet} />}
          <SlideArea view={view} />
          <PasteWays view={view} />
          <NotesBox view={view} />
        </div>
        <Panels view={view} />
      </div>
      <StatusLine view={view} />
      <ContextMenus view={view} />
      <QuestionRoom keysAfterwards={view.keysAfterQuestion}>
        <Dialogs view={view} />
        <Questions view={view} />
      </QuestionRoom>
      <Present view={view} />
    </div>
  )
}
export function DeckEditor(input: DeckEditorInput): ReactNode {
  return <Opened key={input.host.view().id} {...input} />
}
