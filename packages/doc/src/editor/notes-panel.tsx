import type { ReactNode } from 'react'
import { IconPress, Press, usePart, useRead } from '@office/draw/editor'
import { referenceTargets } from './reference-targets.ts'
import { Empty, Part, Writing, type Open } from './panel-fields.tsx'
import { setFootnote } from './raw-edits.ts'
import { EndnotesPanel } from './endnotes-panel.tsx'
import { noteText } from './note-text.ts'

export function NotesPanel({ view }: Open): ReactNode {
  const notes = useRead(view.host, ({ reader }) =>
      referenceTargets(reader)
        .filter((t) => t.kind === 'footnote')
        .map((t) => ({ ...t, text: noteText(reader, t.at) })),
    ),
    canEdit = usePart(view.followers, 'state', () => view.canEdit)
  return (
    <>
      {canEdit ? (
        <Part title="Footnotes">
          <p className="ao-quiet">Put the caret behind the word that the note belongs to</p>
          <div className="ao-sides">
            <Press
              says="Add a footnote"
              look="plain"
              onPress={() => {
                view.openDialog('footnote')
              }}
            />
          </div>
        </Part>
      ) : null}
      {notes.length === 0 ? (
        <Empty>No footnotes yet</Empty>
      ) : (
        <div className="ao-panel-part">
          {notes.map((n, i) => (
            <div key={n.at} className="ao-thread">
              <div className="ao-row">
                <button
                  type="button"
                  className="ao-link-words"
                  onClick={() => {
                    view.goToNote(n.at)
                  }}
                >
                  Footnote {n.label ?? i + 1}
                </button>
                {canEdit ? (
                  <IconPress
                    says="Delete this footnote"
                    icon="bin"
                    onPress={() => {
                      view.edit([setFootnote(n.at, null)], 'Delete a footnote')
                    }}
                  />
                ) : null}
              </div>
              {canEdit ? (
                <Writing
                  key={n.text}
                  says={`Footnote ${n.label ?? i + 1}`}
                  button="Save"
                  initialText={n.text}
                  off={false}
                  onSave={(text) => view.edit([setFootnote(n.at, text)], 'Change a footnote')}
                />
              ) : (
                <p>{n.text}</p>
              )}
            </div>
          ))}
        </div>
      )}
      <EndnotesPanel view={view} />
    </>
  )
}
