import { useId, useState, type ReactNode } from 'react'
import type { FileHost } from '@office/core'
import type { FontBook } from '@office/draw'
import { goRound, QuestionRoom } from '@office/draw/editor'
import type { DeckReader } from '../model/deck.ts'
import { ContextMenus } from './context-menus.tsx'
import { DeckView } from './deck-view.ts'
import { Dialogs } from './dialogs.tsx'
import { NotesBox } from './notes-box.tsx'
import { Panels } from './panels.tsx'
import { PasteWays } from './paste-ways.tsx'
import { Present } from './present.tsx'
import { Questions } from './questions-shown.tsx'
import { SlideArea } from './slide-area.tsx'
import { SlidePaint } from './slide-paint.ts'
import { SlideStrip } from './slide-strip.tsx'
import { StatusLine } from './status-line.tsx'
import { Toolbar } from './toolbar.tsx'

export interface DeckEditorInput { readonly host: FileHost<DeckReader>; readonly fonts: FontBook; readonly place?: string }
function Opened({ host, fonts, place }: DeckEditorInput): ReactNode {
  const [view] = useState(() => new DeckView(host, fonts, new SlidePaint(), place)), id = useId(), { root } = view
  return <div ref={root} className="ao ao-deck" onKeyDown={(event) => { goRound(event, view.takeKeys) }}>
    <Toolbar view={view} />
    <div className="ao-deck-middle"><SlideStrip view={view} id={id} /><div className="ao-desk"><SlideArea view={view} /><PasteWays view={view} /><NotesBox view={view} /></div><Panels view={view} /></div>
    <StatusLine view={view} /><ContextMenus view={view} /><QuestionRoom keysAfterwards={view.keysAfterQuestion}><Dialogs view={view} /><Questions view={view} /></QuestionRoom><Present view={view} />
  </div>
}
export function DeckEditor({ host, fonts, place }: DeckEditorInput): ReactNode { return <Opened key={host.view().id} host={host} fonts={fonts} {...(place === undefined ? {} : { place })} /> }
