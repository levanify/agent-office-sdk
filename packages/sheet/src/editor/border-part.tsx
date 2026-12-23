import { useState, type ReactNode } from 'react'
import { Chosen, Colours, Part, Press, usePart, usePartOfFile } from '@office/draw/editor'
import { addressesOf } from './command-edits.ts'
import { borderSides, lineNames } from './number-formats.data.ts'
import type { Open } from './panel-fields.tsx'
import { setStyle } from './raw-edits.ts'
import { inkSaid } from './rule-ink.ts'

export function BorderPart({ view }: Open): ReactNode {
  const [kind, setKind] = useState<(typeof lineNames)[number]['value']>('thin'),
    [colour, setColour] = useState<string>('#000000')
  const theme = usePartOfFile(view.host, (file) => file.reader.theme.colours),
    off = !usePart(view.followers, 'state', () => view.canEdit),
    put = (says: string, side: string, line: string | null): void => {
      view.edit(
        addressesOf(view).map((range) =>
          setStyle(range, {
            borders: { [side]: line === null ? null : { kind: line, colour: inkSaid(view.book, colour) } },
          }),
        ),
        says,
      )
    }
  return (
    <Part title="Borders">
      <div className="ao-pair">
        <Chosen says="Line" value={kind} options={lineNames} off={off} onChoose={setKind} />
        <div className="ao-field">
          Colour
          <Colours
            says="Colour of the line"
            icon="line"
            value={colour}
            off={off}
            theme={theme}
            onChoose={(c) => {
              if (c !== null) setColour(c)
            }}
          />
        </div>
      </div>
      <div className="ao-sides">
        {borderSides.map(({ side, says }) => (
          <Press
            key={side}
            says={says}
            look="plain"
            off={off}
            onPress={() => {
              put(`Borders: ${says.toLowerCase()}`, side, kind)
            }}
          />
        ))}
        <Press
          says="None"
          look="plain"
          off={off}
          onPress={() => {
            put('No borders', 'all', null)
          }}
        />
      </div>
    </Part>
  )
}
