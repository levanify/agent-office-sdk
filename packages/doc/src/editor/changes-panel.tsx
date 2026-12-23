import { useState, type ReactNode } from 'react'
import { IconPress, Press, usePart, useRead } from '@office/draw/editor'
import { trackedChanges } from '../model/change-list.ts'
import { wordsHere } from './link-target.ts'
import { Chosen, Empty, Part, Writing, type Open } from './panel-fields.tsx'
import { reviewChanges, setText, setTextStyle } from './raw-edits.ts'
import { short, when } from './said-in-panels.ts'

const kinds = {
    insert: 'Added',
    delete: 'Deleted',
    'move-from': 'Moved away',
    'move-to': 'Moved here',
    format: 'New look',
  } as const,
  everyone = 'Everyone',
  most = 150
export function ChangesPanel({ view }: Open): ReactNode {
  const all = useRead(view.host, ({ reader }) =>
      trackedChanges(reader).map(({ number, kind, by, when: at, block, text }) => ({
        number,
        kind,
        by,
        at,
        block: String(block),
        text,
      })),
    ),
    canEdit = usePart(view.followers, 'state', () => view.canEdit),
    [by, setBy] = useState<string>(everyone)
  const authors = [...new Set(all.map((c) => c.by))],
    author = authors.includes(by) ? by : everyone,
    shown = all.filter((c) => author === everyone || c.by === author),
    every = (accept: boolean): void => {
      view.edit(
        [reviewChanges('all', accept, author === everyone ? undefined : author)],
        accept ? 'Accept the changes' : 'Refuse the changes',
      )
    }
  const chosen = usePart(view.followers, 'state', () => JSON.stringify([view.over, wordsHere(view, false).words]))
  const selected = usePart(view.followers, 'state', () => {
    const { from, to } = wordsHere(view, false)
    return from !== to
  })
  const oneParagraph = usePart(view.followers, 'state', () => view.over.from.block === view.over.to.block)
  const propose = (text: string): boolean => {
    const { block, from, to } = wordsHere(view, false)
    return view.edit([setText(block, text, { from, to }, true)], 'Suggest a change')
  }
  const suggestStyle = (style: { readonly bold: true } | { readonly italic: true }): void => {
    const { block, from, to } = wordsHere(view, false)
    view.edit([setTextStyle(block, style, { from, to }, undefined, true)], 'Suggest formatting')
  }
  const compose = !canEdit ? null : (
    <Part title="Suggest a change">
      {!oneParagraph ? (
        <p>Select text in one paragraph</p>
      ) : (
        <>
          <Writing
            key={chosen}
            says={selected ? 'Replacement text' : 'Text to insert'}
            button={selected ? 'Suggest replacement' : 'Suggest insertion'}
            off={false}
            onSave={propose}
          />
          {selected ? (
            <div className="ao-row">
              <Press
                says="Suggest bold"
                look="plain"
                onPress={() => {
                  suggestStyle({ bold: true })
                }}
              />
              <Press
                says="Suggest italics"
                look="plain"
                onPress={() => {
                  suggestStyle({ italic: true })
                }}
              />
            </div>
          ) : null}
          {selected ? (
            <Press
              says="Suggest deletion"
              look="plain"
              onPress={() => {
                propose('')
              }}
            />
          ) : null}
        </>
      )}
    </Part>
  )
  if (all.length === 0)
    return (
      <>
        {compose}
        <Empty>No tracked changes in this document</Empty>
      </>
    )
  return (
    <>
      {compose}
      <Part title={all.length === 1 ? 'One tracked change' : `${all.length} tracked changes`}>
        <p className="ao-quiet">The text shows the document as if they were accepted</p>
        {authors.length > 1 ? (
          <Chosen
            says="By"
            value={author}
            options={[everyone, ...authors].map((value) => ({ value, says: value === '' ? 'Somebody' : value }))}
            onChoose={setBy}
          />
        ) : null}
        {canEdit ? (
          <div className="ao-sides">
            <Press
              says="Accept all"
              look="main"
              onPress={() => {
                every(true)
              }}
            />
            <Press
              says="Refuse all"
              look="plain"
              onPress={() => {
                every(false)
              }}
            />
          </div>
        ) : null}
      </Part>
      <div className="ao-panel-part">
        {shown.slice(0, most).map((c) => (
          <div key={`${c.number} ${c.block} ${c.text.slice(0, 20)}`} className="ao-thread" data-change={c.kind}>
            <div className="ao-row">
              <button
                type="button"
                className="ao-link-words"
                onClick={() => {
                  view.goToPlace(c.block)
                }}
              >
                {kinds[c.kind]}
              </button>
              {canEdit ? (
                <>
                  <IconPress
                    says="Accept"
                    icon="check"
                    onPress={() => {
                      view.edit([reviewChanges([`change ${c.number}`], true)], 'Accept a change')
                    }}
                  />
                  <IconPress
                    says="Refuse"
                    icon="close"
                    onPress={() => {
                      view.edit([reviewChanges([`change ${c.number}`], false)], 'Refuse a change')
                    }}
                  />
                </>
              ) : null}
            </div>
            {c.text.trim() === '' ? null : <p>{short(c.text.trim())}</p>}
            <span className="ao-quiet">{[c.by, when(c.at)].filter((x) => x !== '').join(', ')}</span>
          </div>
        ))}
        {shown.length > most ? <p className="ao-quiet">These are the first {most}</p> : null}
      </div>
    </>
  )
}
