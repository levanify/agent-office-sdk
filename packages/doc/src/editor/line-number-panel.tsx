import { usePart, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { lineNumbersOf, type LineNumbers } from '../model/line-numbers.ts'
import { readBlockId } from '../model/ids.ts'
import { Chosen, Part, Tick, Written, type Open } from './panel-fields.tsx'
import { setSection, setParagraphStyle } from './raw-edits.ts'

function Count({
  says,
  value,
  onDone,
  off,
}: {
  readonly says: string
  readonly value: number
  readonly onDone: (n: number) => void
  readonly off: boolean
}): ReactNode {
  const [errors, setErrors] = useState(0)
  return (
    <>
      <Written
        key={errors}
        says={says}
        value={String(value)}
        off={off}
        onDone={(text) => {
          const n = Number(text)
          if (!/^\d+$/.test(text) || n < 1 || n > 32767) {
            setErrors(errors + 1)
            return
          }
          setErrors(0)
          onDone(n)
        }}
      />
      {errors > 0 ? <p role="alert">Enter a whole number from 1 to 32,767.</p> : null}
    </>
  )
}
export function LineNumberPanel({
  view,
  section,
  all,
  off,
}: Open & { readonly section: number; readonly all: boolean; readonly off: boolean }): ReactNode {
  const here = usePart(view.followers, 'state', () => readBlockId(view.over.from.block))
  const { numbers, suppressed } = useRead(view.host, ({ reader }) => {
    const one = reader.sections.find((s) => s.number === section) ?? reader.sections.at(-1)
    const at = here === undefined ? undefined : reader.blockAt(here)
    const item = at === undefined ? undefined : reader.blocks[at]
    return {
      numbers: lineNumbersOf(one?.properties),
      suppressed:
        item?.kind === 'paragraph' ? reader.formatting.paragraph(item.element).suppressLineNumbers : undefined,
    }
  })
  const apply = (lineNumbers: LineNumbers | null): void => {
    view.edit([setSection(all ? 'all' : 'section ' + section, { lineNumbers })], 'Line numbers')
  }
  return (
    <Part title="Line numbers">
      <Tick
        says="Show line numbers"
        on={numbers !== undefined}
        off={off}
        onTurn={(on) => apply(on ? { step: 1, start: 1, restart: 'page' } : null)}
      />
      {numbers === undefined ? null : (
        <>
          <Chosen
            says="Restart line numbers"
            value={numbers.restart}
            options={[
              { value: 'page', says: 'Each page' },
              { value: 'section', says: 'Each section' },
              { value: 'continuous', says: 'Continuous' },
            ]}
            off={off}
            onChoose={(restart) => apply({ ...numbers, restart })}
          />
          <div className="ao-pair">
            <Count
              says="First line number"
              value={numbers.start}
              off={off}
              onDone={(start) => apply({ ...numbers, start })}
            />
            <Count says="Count by" value={numbers.step} off={off} onDone={(step) => apply({ ...numbers, step })} />
          </div>
          {suppressed === undefined ? null : (
            <Tick
              says="Exclude selected paragraphs"
              on={suppressed}
              off={off}
              onTurn={(suppressLineNumbers) => {
                view.edit(
                  [setParagraphStyle(view.chosenParagraphs, { style: { suppressLineNumbers } })],
                  'Count selected lines',
                )
              }}
            />
          )}
        </>
      )}
    </Part>
  )
}
