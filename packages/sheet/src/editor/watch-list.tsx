import { Part, Press, usePart, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { columnLetters } from '../model/address.ts'
import { watched, watchSpots } from '../model/watched.ts'
import { cellAt, shownText } from '../read/cell-reply.ts'
import { cellName } from '../read/places.ts'
import { setCellWatch } from './raw-edits.ts'
import { oneCell } from './states/choosing.ts'
import type { Open } from './panel-fields.tsx'

const page = 50
export function WatchList({ view }: Open): ReactNode {
  const [count, show] = useState(page)
  const active = usePart(view.followers, 'state', () => view.state.choice.active)
  const id = usePart(view.followers, 'state', () => view.sheet.id)
  const { items, more, can, chosen, on } = useRead(view.host, ({ reader, role }) => {
    const sheet = reader.sheet(id)
    const all = reader.sheets.flatMap((tab) => watchSpots(tab).map((at) => ({ tab, at })))
    const items = all.slice(0, count).map(({ tab, at }) => ({
      sheet: tab.id,
      at,
      address: cellName(tab, at.row, at.column),
      shown: shownText(reader, cellAt({ sheet: tab, ...at })),
    }))
    return {
      items,
      more: all.length > count,
      can:
        (role === 'owner' || role === 'editor') &&
        sheet?.parts.protection === null &&
        sheet.parts.view.foreignWatches !== true,
      chosen: sheet === undefined ? '' : cellName(sheet, active.row, active.column),
      on: sheet !== undefined && watched(sheet, active.row, active.column),
    }
  })
  const label = (on ? 'Stop watching ' : 'Watch ') + columnLetters(active.column) + active.row
  return (
    <Part title="Watched cells">
      <Press
        says={label}
        look="plain"
        off={!can || !view.can('setCellWatch')}
        onPress={() => {
          view.edit([setCellWatch(chosen, !on)], label)
        }}
      />
      <p className="ao-quiet">Everyone who can read this file can see its watches.</p>
      <div className="ao-list">
        {items.map((item) => (
          <button
            key={item.address}
            className="ao-jump"
            type="button"
            onClick={() => {
              view.goTo(item.sheet, oneCell(item.at).picks[0])
            }}
          >
            {item.address + ' ' + (item.shown === '' ? 'Blank' : item.shown)}
          </button>
        ))}
      </div>
      {more ? (
        <Press
          says="Show more watches"
          look="plain"
          onPress={() => {
            show(count + page)
          }}
        />
      ) : null}
    </Part>
  )
}
