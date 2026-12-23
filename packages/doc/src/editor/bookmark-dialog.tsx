import { useState, type ReactNode } from 'react'
import { Press, Question, usePart } from '@office/draw/editor'
import { namedEntries } from '../model/named-bookmarks.ts'
import { same, useCanEdit, useDocumentNow } from './answers-to-fields.ts'
import { isStillThere } from './caret-behind.ts'
import { Entry, type Open } from './panel-fields.tsx'
import { bookmark, setHyperlink } from './raw-edits.ts'
import { wordsHere } from './link-target.ts'
import { textIn } from './stretch-edits.ts'

const selection = (view: Open['view']) => ({ over: wordsHere(view, false), link: wordsHere(view, true) })
export function BookmarkDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const [{ over, link }] = useState(() => selection(view)),
    { targets, words } = useDocumentNow(view, (doc) => ({
      targets: [...namedEntries(doc)],
      words: { there: isStillThere(view, over.block), text: textIn(doc, over.block) },
    })),
    [wordsThen] = useState(words)
  const [selected, select] = useState('')
  const [name, write] = useState('')
  const canEdit = useCanEdit(view),
    mayMark = usePart(view.followers, 'state', () => view.can('bookmark')),
    wordsMoved = !canEdit || !same(wordsThen, words),
    isGone = !targets.some((t) => !t.bookmark.missing && t.bookmark.name === selected),
    changed = !canEdit || !mayMark || (selected === '' ? wordsMoved : isGone)
  const valid = /^[A-Za-z][A-Za-z0-9_]{0,39}$/.test(name)
  const taken = targets.some(
    (t) => !t.bookmark.missing && t.bookmark.name !== selected && t.bookmark.name.toLowerCase() === name.toLowerCase(),
  )
  const commit = (remove: boolean): void => {
    if (changed) return
    const reach = over.from === over.to ? {} : { part: { from: over.from, to: over.to } }
    const edit =
      selected === ''
        ? bookmark(name, { at: over.block, ...reach })
        : bookmark(selected, { rename: remove ? null : name })
    if (view.edit([edit], remove ? 'Remove a bookmark' : selected === '' ? 'Add a bookmark' : 'Rename a bookmark'))
      close()
  }
  return (
    <Question
      title="Bookmarks"
      onLeave={close}
      buttons={
        <>
          <Press says="Done" look="plain" onPress={close} />
          {selected === '' ? null : (
            <Press says="Remove bookmark" look="plain" off={changed} onPress={() => commit(true)} />
          )}
          <Press
            says={selected === '' ? 'Add bookmark' : 'Rename bookmark'}
            look="main"
            off={changed || !valid || taken || selected === name}
            onPress={() => commit(false)}
          />
        </>
      }
    >
      <div className="ao-stack">
        <Entry says="Bookmark name" value={name} hint="Sales" onChange={write} />
        {changed ? (
          <p role="alert">The document changed. Reopen Bookmarks to use the current selection.</p>
        ) : taken ? (
          <p role="alert">That name is already in use.</p>
        ) : (
          <p className="ao-quiet">Start with a letter. Use up to 40 letters, numbers or underscores.</p>
        )}
        {targets.map(({ bookmark: item, place }) =>
          item.missing ? (
            <p key={place}>Missing destination {item.name}</p>
          ) : (
            <div key={place} className="ao-row">
              <Press
                says={'Go to ' + item.name}
                look="plain"
                onPress={() => {
                  close()
                  view.goToBookmark(item.name)
                }}
              />
              <Press
                says={'Edit ' + item.name}
                look="plain"
                off={!canEdit || !mayMark}
                onPress={() => {
                  select(item.name)
                  write(item.name)
                }}
              />
              <Press
                says={'Link to ' + item.name}
                look="plain"
                off={wordsMoved || link.from === link.to || !view.can('setHyperlink')}
                onPress={() => {
                  if (
                    view.edit([setHyperlink(link.block, place, { from: link.from, to: link.to })], 'Link to bookmark')
                  )
                    close()
                }}
              />
            </div>
          ),
        )}
      </div>
    </Question>
  )
}
