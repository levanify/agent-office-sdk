import type { ReactNode } from 'react'
import { IconPress, Press, usePart, useRead } from '@office/draw/editor'
import { endnotesIn } from '../model/address.ts'
import { noteMarks } from '../model/footnote-numbers.ts'
import { behindText, insertHere } from './caret-behind.ts'
import { Empty, Part, Writing, type Open } from './panel-fields.tsx'
import { endnote } from './raw-edits.ts'
import { noteText } from './note-text.ts'

export function EndnotesPanel({ view }: Open): ReactNode {
  const notes = useRead(view.host, ({ reader }) => {
    if (reader.related('endnotes') === undefined) return []
    const marks = noteMarks(reader, 'endnote')
    return endnotesIn(reader).flatMap((at) => {
      const mark = marks.get(reader.find(at)?.attributes['w:id'] ?? '')
      return mark === undefined ? [] : [{ at, text: noteText(reader, at), mark }]
    })
  })
  const canEdit = usePart(view.followers, 'state', () => view.canEdit && view.can('endnote'))
  return (
    <Part title="Endnotes">
      {canEdit ? (
        <Writing
          says="New endnote"
          button="Add endnote"
          off={false}
          onSave={(text) => {
            const { block, at } = view.over.to
            return insertHere(view, [endnote(block, text, at)], 'Add an endnote', behindText(view, { block, at }))
          }}
        />
      ) : null}
      {notes.length === 0 ? <Empty>No endnotes yet</Empty> : null}
      {notes.map(({ at, text, mark }, i) => {
        const title = 'Endnote ' + (mark.label === '' ? String(i + 1) : mark.label)
        return (
          <div key={at} className="ao-thread">
            <div className="ao-row">
              <button type="button" className="ao-link-words" onClick={() => view.goToNote(at)}>
                {title}
              </button>
              <Press
                says="Go to mark"
                look="plain"
                onPress={() => {
                  const spot = { block: mark.reference, at: mark.offset }
                  view.choose({ from: spot, to: spot })
                }}
              />
              {canEdit ? (
                <IconPress
                  says="Delete this endnote"
                  icon="bin"
                  onPress={() => {
                    view.edit([endnote(at, null)], 'Delete an endnote')
                  }}
                />
              ) : null}
            </div>
            {canEdit ? (
              <Writing
                key={text}
                says={title}
                button="Save endnote"
                initialText={text}
                off={false}
                onSave={(next) => view.edit([endnote(at, next)], 'Change an endnote')}
              />
            ) : (
              <p>{text}</p>
            )}
          </div>
        )
      })}
    </Part>
  )
}
