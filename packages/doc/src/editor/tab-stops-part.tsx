import type { ReactNode } from 'react'
import { Press, usePart, useRead } from '@office/draw/editor'
import { sameTabPosition, type TabStop } from '../model/paragraph-format.ts'
import { readBlockId } from '../model/ids.ts'
import { stopsInput } from '../model/tab-stops.ts'
import { Amount, Chosen, Part, type Open } from './panel-fields.tsx'

const kinds = [
  { value: 'left', says: 'Left' },
  { value: 'center', says: 'Centre' },
  { value: 'right', says: 'Right' },
  { value: 'decimal', says: 'Decimal point' },
  { value: 'bar', says: 'Vertical line' },
] as const
const leaders = [
  { value: 'none', says: 'None' },
  { value: 'dot', says: 'Dots' },
  { value: 'hyphen', says: 'Dashes' },
  { value: 'underscore', says: 'Line' },
  { value: 'heavy', says: 'Thick line' },
  { value: 'middleDot', says: 'Raised dots' },
] as const
const apart = 36,
  most = 64

export function TabStopsPart({ view }: Open): ReactNode {
  const canEdit = usePart(view.followers, 'state', () => view.canEdit),
    block = usePart(view.followers, 'state', () => view.over.from.block)
  const paragraphAt = () => {
    const id = readBlockId(block)
    return id === undefined ? undefined : view.doc.find(id)
  }
  const stops = useRead(view.host, ({ reader }) => {
    const id = readBlockId(block),
      element = id === undefined ? undefined : reader.find(id)
    return element?.name === 'w:p' ? reader.formatting.paragraph(element).tabs : []
  })
  const set = (wanted: readonly TabStop[]): void => {
    const element = paragraphAt()
    if (element?.name === 'w:p') view.restyleParagraphs({ tabs: stopsInput(view.doc, element, wanted) }, 'Tab stops')
  }
  const change = (index: number, by: Partial<TabStop>): void => {
    const next = stops.map((stop, i) => (i === index ? { ...stop, ...by } : stop)),
      moved = by.at
    if (moved !== undefined && stops.some((stop, i) => i !== index && sameTabPosition(stop.at, moved)))
      view.say('There is already a tab stop there')
    else set(next)
  }
  return (
    <Part title="Tab stops">
      {stops.map((stop, i) => (
        <div key={stop.at} role="group" aria-label={`Tab stop ${i + 1}`}>
          <div className="ao-pair">
            <Amount
              says="Position"
              value={stop.at}
              unit="pt"
              off={!canEdit}
              least={0}
              most={1584}
              onDone={(at) => {
                if (at !== stop.at) change(i, { at })
              }}
            />
            <Chosen
              says="Text lines up"
              value={stop.kind}
              options={kinds}
              off={!canEdit}
              onChoose={(kind) => {
                change(i, { kind })
              }}
            />
          </div>
          <div className="ao-pair">
            <Chosen
              says="Fill before it"
              value={leaders.find((l) => l.value === stop.leader)?.value ?? 'none'}
              options={leaders}
              off={!canEdit || stop.kind === 'bar'}
              onChoose={(leader) => {
                change(i, { leader: leader === 'none' ? undefined : leader })
              }}
            />
            {canEdit ? (
              <Press
                says="Remove tab stop"
                look="plain"
                onPress={() => {
                  set(stops.filter((_, other) => other !== i))
                }}
              />
            ) : null}
          </div>
        </div>
      ))}
      <Press
        says="Add a tab stop"
        look="plain"
        off={!canEdit || stops.length >= most}
        onPress={() => {
          set([...stops, { at: (stops.at(-1)?.at ?? 0) + apart, kind: 'left', leader: undefined }])
        }}
      />
    </Part>
  )
}
