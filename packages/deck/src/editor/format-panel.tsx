import { useState, type ReactNode } from 'react'
import { isRefusal } from '@office/core'
import { Chosen, Entry, Part, Press, Tick, usePart, useRead } from '@office/draw/editor'
import { anchorOf } from '../model/address.ts'
import { formatTarget, groupsFor, sourceFormat, transferable, type FormatGroup } from '../model/format-transfer.ts'
import { shapesOn } from '../model/shapes.ts'
import type { Open } from './panel-fields.tsx'
import { copyFormat } from './raw-edits.ts'

const names = {
  fill: 'Copy fill',
  line: 'Copy line',
  effects: 'Copy effects',
  text: 'Copy text style',
  paragraph: 'Copy paragraph style',
} as const

export function FormatPanel({ view }: Open): ReactNode {
  const { shapes, slide, cells, canEdit } = usePart(view.followers, 'state', () => view.look)
  const [from, setFrom] = useState('')
  const [cell, setCell] = useState('A1')
  const [selected, select] = useState<readonly FormatGroup[]>(['fill'])
  const { options, table, source, targets, available } = useRead(view.host, ({ reader }) => {
    const targets = shapes.map((s) => [slide, s.id, ...(cells ? [cells.from.row, cells.from.column] : [])].join('/'))
    const options = reader.slides.flatMap((entry, index) =>
      shapesOn(reader.tree(entry.path)).flatMap((shape, i) => {
        const value = anchorOf({ slide: entry, shape })
        if (
          targets.includes(value) ||
          !['text', 'shape', 'line', 'picture', 'table'].includes(shape.kind) ||
          shape.element.name === 'mc:AlternateContent'
        )
          return []
        return [
          {
            value,
            says: 'Slide ' + (index + 1) + ' / ' + (shape.name !== '' ? shape.name : shape.kind) + ' (' + (i + 1) + ')',
            table: shape.kind === 'table',
          },
        ]
      }),
    )
    const table = options.find((o) => o.value === from)?.table
    const place = formatTarget(reader, table ? from + '/' + cell.trim() : from)
    const sample = isRefusal(place) ? undefined : sourceFormat(reader, place)
    const source = isRefusal(place) ? undefined : anchorOf(place.found)
    const supported = targets.map((address) => {
      const target = formatTarget(reader, address)
      return isRefusal(target) ? [] : groupsFor(target)
    })
    const available =
      !sample || isRefusal(sample) || isRefusal(place)
        ? []
        : groupsFor(place).filter(
            (key) => transferable(sample[key]) && supported.every((groups) => groups.includes(key)),
          )
    return { options, table, source, targets, available }
  })
  if (targets.length === 0 || options.length === 0) return null
  const multiple = cells !== undefined && (cells.from.row !== cells.to.row || cells.from.column !== cells.to.column)
  const attributes = available.filter((key) => selected.includes(key))
  const off = !canEdit || multiple || source === undefined || targets.includes(source) || attributes.length === 0
  return (
    <Part title="Copy formatting">
      <Chosen
        says="Copy format from"
        value={from}
        options={[{ value: '', says: 'Choose an object' }, ...options]}
        off={!canEdit}
        onChoose={setFrom}
      />
      {table ? <Entry says="Source cell" value={cell} onChange={setCell} /> : null}
      {multiple ? (
        <p>Select one target cell.</p>
      ) : from !== '' && available.length === 0 ? (
        <p>Choose a source and target that share a format.</p>
      ) : null}
      {available.map((key) => (
        <Tick
          key={key}
          says={names[key]}
          on={selected.includes(key)}
          off={!canEdit}
          onTurn={(on) => select(on ? [...selected, key] : selected.filter((k) => k !== key))}
        />
      ))}
      <Press
        says="Copy formatting"
        off={off}
        onPress={() => {
          if (source !== undefined && !off) view.edit([copyFormat(source, targets, attributes)], 'Copy formatting')
        }}
      />
    </Part>
  )
}
