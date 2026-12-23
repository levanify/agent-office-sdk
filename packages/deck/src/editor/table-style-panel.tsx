import { useState, type ReactNode } from 'react'
import { Amount, Chosen, Part, Press, usePart, useRead } from '@office/draw/editor'
import { child } from '@office/ooxml'
import { settingsOf } from '../layout/draw-table.ts'
import { findPlace } from '../model/address.ts'
import { cellsOf, rowsOf } from '../model/table-cells.ts'
import { tableIn } from '../model/table-ids.ts'
import { sides, type SideName } from '../model/table-look.ts'
import { addressOfCells } from './chosen-cells.ts'
import type { Open } from './panel-fields.tsx'
import { setTableCells } from './raw-edits.ts'

const labels = { left: 'Left', right: 'Right', top: 'Top', bottom: 'Bottom' } as const
export function TableStylePanel({ view }: Open): ReactNode {
  const box = usePart(view.followers, 'state', () => view.facts.cells)
  const look = usePart(view.followers, 'state', () => view.look)
  const [side, setSide] = useState<SideName>('bottom')
  const [width, setWidth] = useState(1)
  const [colour, setColour] = useState('#1b2937')
  const [active] = look.shapes,
    at = look.slide + '/' + (active?.id ?? '')
  const rows = useRead(view.host, ({ reader }) => {
    const table = tableIn(findPlace(reader, at)?.shape?.shown)
    return table === undefined ? undefined : rowsOf(table)
  })
  if (!active || !box || !rows) return null
  const range = addressOfCells(box)
  const off = !look.canEdit || !view.can('setTableCells')
  const parts = rows.slice(box.fromRow, box.toRow + 1).flatMap((row) =>
    cellsOf(row)
      .slice(box.fromColumn, box.toColumn + 1)
      .map((cell) => settingsOf(child(cell, 'a:tcPr')).insets),
  )
  const chosen = (side: SideName) => (parts.every((p) => p[side] === parts[0]?.[side]) ? parts[0]?.[side] : undefined)
  const change = (style: Readonly<Record<string, unknown>>, label: string) => {
    view.edit([setTableCells(at, range, { style })], label)
  }
  const apply = (visible: boolean) => {
    change(
      { borders: { [side]: visible ? { width, colour } : 'none' } },
      visible ? 'Set a cell border' : 'Remove a cell border',
    )
  }
  return (
    <>
      <Part title="Cell margins">
        <div className="ao-pair">
          {sides.map((name) => (
            <Amount
              key={name}
              says={labels[name] + ' cell margin'}
              least={0}
              most={1000}
              unit="pt"
              off={off}
              value={chosen(name)}
              onDone={(value) => {
                change({ margins: { [name]: value } }, 'Change cell margins')
              }}
            />
          ))}
        </div>
      </Part>
      <Part title="Cell borders">
        <Chosen
          says="Border side"
          options={sides.map((value) => ({ value, says: labels[value] }))}
          value={side}
          onChoose={setSide}
          off={off}
        />
        <Amount says="Border width" value={width} least={0.01} most={1584} unit="pt" onDone={setWidth} off={off} />
        <label className="ao-field">
          Border colour
          <input
            type="color"
            value={colour}
            disabled={off}
            onChange={(event) => {
              setColour(event.currentTarget.value)
            }}
          />
        </label>
        <div className="ao-sides">
          <Press
            says="Apply border"
            look="plain"
            off={off}
            onPress={() => {
              apply(true)
            }}
          />
          <Press
            says="Remove border"
            look="plain"
            off={off}
            onPress={() => {
              apply(false)
            }}
          />
        </div>
      </Part>
    </>
  )
}
