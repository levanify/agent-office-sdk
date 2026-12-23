import { AutomaticRefresh } from './workbook-refresh.tsx'
import { useState, type ReactNode } from 'react'
import { Empty, IconPress, inFileOrder, Part, Press, usePart, useRead, type LinkState } from '@office/draw/editor'
import { readersOf } from '../changing/outside-books.ts'
import { orderOfPlace } from './choice-keys.ts'
import type { Open } from './panel-fields.tsx'
import { removeLink, removeSource, setOutsideLinks, updateLinks } from './raw-edits.ts'

const states: Readonly<Record<LinkState, string>> = {
  current: 'Up to date',
  changed: 'The number has changed',
  gone: 'Its source has no number now',
  not_checked_yet: 'Not checked yet',
  not_visible_to_you: 'You may not open its file',
}
const when = (moment: string): string =>
  new Intl.DateTimeFormat(undefined, { dateStyle: 'medium' }).format(new Date(moment))
const gone = 'Its place is gone',
  most = 200
function Outside({ view, off }: Open & { readonly off: boolean }): ReactNode {
  const books = useRead(view.host, ({ reader }) =>
      reader.outside.map((o) => {
        const readers = readersOf(reader, o),
          [first] = readers,
          row = first?.sheet.rows.positionOf(first.row),
          column = first?.sheet.columns.positionOf(first.column)
        return {
          number: o.number,
          name: o.name === '' ? `Workbook ${o.number}` : o.name,
          count: readers.length,
          first:
            first === undefined || row === undefined || column === undefined
              ? undefined
              : { sheet: first.sheet.id, row, column },
        }
      }),
    ),
    [sure, setSure] = useState<number>()
  return books.length === 0 ? null : (
    <Part title="Other workbooks in formulas">
      <p className="ao-quiet">We cannot open these. Their last known numbers stay until you decide</p>
      {books.map(({ number, name, count, first }) => (
        <div key={number} className="ao-thread">
          <div className="ao-row">
            <button
              type="button"
              className="ao-link-words"
              disabled={first === undefined}
              onClick={() => {
                if (first !== undefined) view.goTo(first.sheet, { from: first, to: first, whole: 'cells' })
              }}
            >
              {name}
            </button>
            <span className="ao-quiet">{count === 1 ? 'One cell' : `${count} cells`}</span>
          </div>
          {sure === number ? (
            <>
              <p>
                The formulas of {count === 1 ? 'this cell' : `these ${count} cells`} go, and the numbers stay. You can
                undo this
              </p>
              <div className="ao-panel-buttons">
                <Press
                  says="Cancel"
                  look="plain"
                  onPress={() => {
                    setSure(undefined)
                  }}
                />
                <Press
                  says="Keep only the numbers"
                  look="main"
                  off={off}
                  onPress={() => {
                    setSure(undefined)
                    view.edit([setOutsideLinks(String(number), 'values')], `Turn the links to ${name} into numbers`)
                  }}
                />
              </div>
            </>
          ) : (
            <div className="ao-sides">
              <Press
                says="Use a file here"
                look="plain"
                off={off}
                onPress={() => {
                  view.openDialog('outside')
                }}
              />
              <Press
                says="Keep only the numbers"
                look="plain"
                off={off}
                onPress={() => {
                  setSure(number)
                }}
              />
            </div>
          )}
        </div>
      ))}
    </Part>
  )
}
export function FilesPanel({ view }: Open): ReactNode {
  const off = !usePart(view.followers, 'state', () => view.canEdit),
    links = usePart(view.followers, 'state', () => view.links.all),
    sources = useRead(view.host, ({ reader }) =>
      inFileOrder(reader.margin.sources, (at) => orderOfPlace(reader, at)).map((s) => ({
        ...s,
        place: reader.addressOf(s.at) ?? gone,
      })),
    ),
    old = links.filter((l) => l.state === 'changed')
  return (
    <>
      <Outside view={view} off={off} />
      <Part title="Numbers from other files">
        <p className="ao-quiet">
          A linked number keeps the number of the other file, and tells you when that one changes
        </p>
        <div className="ao-sides">
          <Press
            says="Add a link"
            look="plain"
            off={off}
            onPress={() => {
              view.openDialog('fileLink')
            }}
          />
          {links.length === 0 ? null : (
            <Press
              says={
                old.length === 0 ? 'Update all' : `Update ${old.length === 1 ? 'one number' : `${old.length} numbers`}`
              }
              look={old.length > 0 ? 'main' : 'plain'}
              off={off}
              onPress={() => {
                view.edit([updateLinks('all')], 'Update the links')
              }}
            />
          )}
        </div>
        {links.some((link) => link.kind === 'derived_from') ? <AutomaticRefresh view={view} /> : null}
        {links.slice(0, most).map((l) => (
          <div key={l.id} className="ao-thread" data-state={l.state}>
            <div className="ao-row">
              <button
                type="button"
                className="ao-link-words"
                disabled={l.place === undefined}
                onClick={() => {
                  view.goToPlace(l.at)
                }}
              >
                {l.place ?? gone}
              </button>
              <IconPress
                says="End this link, and keep the number"
                icon="close"
                off={off}
                onPress={() => {
                  view.edit([removeLink(l.id)], 'End a link')
                }}
              />
            </div>
            <p>
              <b>{l.shown === '' ? String(l.value ?? '') : l.shown}</b> <span className="ao-quiet">{l.address}</span>
            </p>
            <div className="ao-row">
              <span
                className="ao-said"
                data-kind={
                  l.state === 'current' ? 'good' : l.state === 'changed' || l.state === 'gone' ? 'warn' : undefined
                }
              >
                {states[l.state]}
              </span>
              {l.state === 'changed' ? (
                <Press
                  says="Update"
                  off={off}
                  onPress={() => {
                    view.edit([updateLinks([l.id])], 'Update a link')
                  }}
                />
              ) : null}
              <Press
                says="Open the file"
                onPress={() => {
                  view.host.openFile(l.artifact, l.address)
                }}
              />
            </div>
          </div>
        ))}
        {links.length > most ? <p className="ao-quiet">And {links.length - most} more</p> : null}
      </Part>
      <Part title="Sources">
        <p className="ao-quiet">Say where a number comes from. The source stays with its cell</p>
        <div className="ao-sides">
          <Press
            says="Add a source for the chosen cell"
            look="plain"
            off={off}
            onPress={() => {
              view.openDialog('source')
            }}
          />
        </div>
        {sources.length === 0 ? (
          <Empty>No sources yet</Empty>
        ) : (
          sources.slice(0, most).map((s) => (
            <div key={s.id} className="ao-thread">
              <div className="ao-row">
                <button
                  type="button"
                  className="ao-link-words"
                  disabled={s.place === gone}
                  onClick={() => {
                    view.goToPlace(s.at)
                  }}
                >
                  {s.place}
                </button>
                <IconPress
                  says="Remove this source"
                  icon="bin"
                  off={off}
                  onPress={() => {
                    view.edit([removeSource(s.id)], 'Remove a source')
                  }}
                />
              </div>
              {s.web === undefined ? null : (
                <p>
                  <a href={s.web} target="_blank" rel="noreferrer">
                    {s.web}
                  </a>
                </p>
              )}
              {s.upload === undefined ? null : (
                <p>
                  <button
                    type="button"
                    className="ao-link-words"
                    onClick={() => {
                      view.host.openFile(s.upload ?? '', s.page === undefined ? undefined : `page ${s.page}`)
                    }}
                  >
                    An uploaded file
                  </button>
                  {s.page === undefined ? '' : `, page ${s.page}`}
                </p>
              )}
              {s.quote === undefined ? null : <blockquote>{s.quote}</blockquote>}
              {s.note === undefined ? null : <p>{s.note}</p>}
              <time className="ao-quiet" dateTime={s.when}>
                {when(s.when)}
              </time>
            </div>
          ))
        )}
        {sources.length > most ? <p className="ao-quiet">And {sources.length - most} more</p> : null}
      </Part>
    </>
  )
}
