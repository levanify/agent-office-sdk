import { useState, type ReactNode } from 'react'
import { usePart, useRead } from '@office/draw/editor'
import { notesOf } from '../model/notes.ts'
import type { DeckView } from './deck-view.ts'
import { setNotes } from './raw-edits.ts'

function Box({ view, slide, saved, off }: { readonly view: DeckView; readonly slide: string; readonly saved: string; readonly off: boolean }): ReactNode {
  const [draft, setDraft] = useState<string>()
  const save = (): void => { if (draft !== undefined && draft !== saved) { if (!view.edit([setNotes(slide, draft)], 'Notes', { at: `${slide}/notes`, text: draft })) return } setDraft(undefined) }
  return <textarea className="ao-notes" aria-label="Notes for the speaker" placeholder={off ? 'No notes' : 'Notes for the speaker'} readOnly={off} value={draft ?? saved} spellCheck={false} onChange={(event) => { setDraft(event.currentTarget.value) }} onBlur={save} onKeyDown={(event) => { event.stopPropagation(); if (event.key === 'Escape') { event.currentTarget.blur(); view.takeKeys() } }} />
}
export function NotesBox({ view }: { readonly view: DeckView }): ReactNode {
  const shown = usePart(view.followers, 'state', () => view.notesShown), slide = usePart(view.followers, 'state', () => view.choice.slide), off = !usePart(view.followers, 'state', () => view.canEdit), saved = useRead(view.host, ({ reader }) => { const entry = reader.slides.find((s) => s.id === slide); return entry === undefined ? '' : notesOf(reader, entry.path).replace(/\v/g, '\n') })
  return shown && slide !== '' ? <Box key={slide} view={view} slide={slide} saved={saved} off={off} /> : null
}
