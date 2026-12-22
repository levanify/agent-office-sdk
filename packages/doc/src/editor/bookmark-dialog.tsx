import { useState, type ReactNode } from 'react'
import { Press, Question, usePart } from '@office/draw/editor'
import { namedEntries } from '../model/named-bookmarks.ts'
import { Entry, type Open } from './panel-fields.tsx'
import { bookmark, setHyperlink } from './raw-edits.ts'
import { wordsHere } from './link-target.ts'

function selection(view: Open['view']) {
  return {
    targets: [...namedEntries(view.doc)],
    over: wordsHere(view, false),
    link: wordsHere(view, true),
    initialVersion: view.doc.version,
  }
}
export function BookmarkDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const [{ targets, over, link, initialVersion }] = useState(() => selection(view))
  const [selected, select] = useState('')
  const [name, write] = useState('')
  const changed = usePart(
    view.followers,
    'state',
    () => view.doc.version !== initialVersion || !view.canEdit || !view.can('bookmark'),
  )
  const valid = /^[A-Za-z][A-Za-z0-9_]{0,39}$/.test(name)
  const taken = targets.some(
    (t) => !t.bookmark.missing && t.bookmark.name !== selected && t.bookmark.name.toLowerCase() === name.toLowerCase(),
  )
  const commit = (remove: boolean): void => {
    if (changed || initialVersion !== view.doc.version || !view.can('bookmark') || !view.canEdit) return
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
                off={changed}
                onPress={() => {
                  close()
                  view.goToBookmark(item.name)
                }}
              />
              <Press
                says={'Edit ' + item.name}
                look="plain"
                off={changed}
                onPress={() => {
                  select(item.name)
                  write(item.name)
                }}
              />
              <Press
                says={'Link to ' + item.name}
                look="plain"
                off={changed || link.from === link.to || !view.can('setHyperlink')}
                onPress={() => {
                  if (
                    initialVersion === view.doc.version &&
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
