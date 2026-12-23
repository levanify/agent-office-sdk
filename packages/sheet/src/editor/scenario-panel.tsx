import { useState, type ReactNode } from 'react'
import { Entry, Part, Press, usePart, useRead } from '@office/draw/editor'
import { writeBox } from '../model/address.ts'
import { scenariosOn } from '../model/scenario-status.ts'
import { withSheet } from './command-edits.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { setScenario } from './raw-edits.ts'

export function ScenarioPanel({ view }: Open): ReactNode {
  const allowed = usePart(view.followers, 'state', () => view.canEdit && view.can('setScenario'))
  const edit = useEditAsOpened(view),
    [title, setTitle] = useState('')
  const [cells, setCells] = useState(() => {
    const { row, column } = view.state.choice.active
    return writeBox({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })
  })
  const on = usePart(view.followers, 'state', () => view.look.sheet)
  const { sheet, cases } = useRead(view.host, ({ reader }) => {
    const found = reader.sheet(on)
    return { sheet: found?.name ?? '', cases: found === undefined ? [] : scenariosOn(found) }
  })
  const inputs = cells
    .split(',')
    .map((at) => at.trim())
    .filter(Boolean)
  if (!allowed && cases.length === 0) return null
  return (
    <Part title="Scenarios">
      {cases.map(({ name, inputs }) => (
        <details key={name}>
          <summary>{name}</summary>
          {inputs.map(({ at, saved, current, state }, i) => (
            <p key={at ?? i}>
              {at ?? 'Deleted input'} · saved {JSON.stringify(saved)} ·{' '}
              {state === 'deleted' ? 'missing' : 'now ' + JSON.stringify(current)}
            </p>
          ))}
          {allowed ? (
            <div className="ao-panel-buttons">
              <Press
                says="Restore scenario"
                off={inputs.some((v) => v.state === 'deleted' || v.state === 'formula')}
                onPress={() => {
                  view.edit([setScenario({ action: 'restore', name, sheet })], 'Restore scenario')
                }}
              />
              <Press
                says="Remove scenario"
                onPress={() => {
                  view.edit([setScenario({ action: 'remove', name, sheet })], 'Remove scenario')
                }}
              />
            </div>
          ) : null}
        </details>
      ))}
      {allowed ? (
        <>
          <Entry says="Scenario name" value={title} onChange={setTitle} />
          <Entry says="Input cells" hint="A1, B3" value={cells} onChange={setCells} />
          <Press
            says="Save scenario"
            off={title.trim() === '' || inputs.length < 1 || inputs.length > 32}
            onPress={() => {
              if (
                edit(
                  [
                    setScenario({
                      action: 'capture',
                      sheet,
                      name: title.trim(),
                      inputs: inputs.map((at) => withSheet(view, at)),
                    }),
                  ],
                  'Save scenario',
                )
              )
                setTitle('')
            }}
          />
        </>
      ) : null}
    </Part>
  )
}
