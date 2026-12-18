import { useState, type ReactNode } from 'react'
import { usePart, usePartOfFile, wayRound } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import { NotesWriting } from './notes-writing.ts'

function Box({ view, slide, off }: { readonly view: DeckView; readonly slide: string; readonly off: boolean }): ReactNode {
  const [{ field, typed, composes, settle }] = useState(() => new NotesWriting(view, slide))
  return <textarea ref={field} className="ao-notes" data-round="bar" aria-description={wayRound} aria-label="Notes for the speaker" placeholder={off ? 'No notes' : 'Notes for the speaker'} readOnly={off} spellCheck={false} onInput={typed} onCompositionStart={() => { composes(true) }} onCompositionEnd={() => { composes(false) }} onBlur={settle} onKeyDown={(event) => { if (event.key === 'Escape') { event.stopPropagation(); event.currentTarget.blur(); view.takeKeys() } }} />
}
export function NotesBox({ view }: { readonly view: DeckView }): ReactNode {
  const shown = usePart(view.followers, 'state', () => view.notesShown), slide = usePart(view.followers, 'state', () => view.choice.slide), off = !usePart(view.followers, 'state', () => view.canEdit), there = usePartOfFile(view.host, ({ reader }) => reader.slides.some((s) => s.id === slide))
  return shown && there ? <Box key={slide} view={view} slide={slide} off={off} /> : null
}
