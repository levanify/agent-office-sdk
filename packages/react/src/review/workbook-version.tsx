import { useState, type ReactNode } from 'react'
import { IconPress, Panel, Press } from '@office/draw/editor'
import type { Failure } from '../connection/failure.ts'
import { Papers } from '../connection/papers.ts'
import { Loads, Wrong } from '../controls/loads.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { ValueOf } from './change-value.tsx'

interface Version {
  readonly id: string
  readonly revision: number
  readonly onBack: () => void
  readonly onClose: () => void
  readonly onRestore: () => void
  readonly busy: boolean
  readonly failure: Failure | undefined
}
export function WorkbookVersion({ id, revision, onBack, onClose, onRestore, busy, failure }: Version): ReactNode {
  const [address, setAddress] = useState(''),
    [place, setPlace] = useState('')
  const { papers } = useConnection()
  const source = Papers.savedOf(papers).ranges.of(`${id} ${revision} ${place}`)
  return (
    <Panel title={`Workbook version ${revision}`} onClose={onClose}>
      <div className="ao-panel-part ao-compare-head">
        <IconPress says="Back to the history" icon="left" onPress={onBack} />
        <span>Saved values and formulas</span>
      </div>
      <div className="ao-panel-part">
        <label>
          Workbook range
          <input
            placeholder="Sheet1!A1:D10"
            value={address}
            onChange={(e) => {
              setAddress(e.currentTarget.value)
            }}
          />
        </label>
        <Press
          says="Show range"
          onPress={() => {
            setPlace(address.trim())
          }}
        />
      </div>
      <Wrong failure={failure} />
      <Loads from={source} says="Getting the saved workbook">
        {({ range, rows, more }) => (
          <div className="ao-panel-part">
            <div style={{ overflowX: 'auto' }}>
              <table className="ao-saved-values">
                <caption>{range}</caption>
                <tbody>
                  {rows.map((row) => (
                    <tr key={row.key}>
                      {row.cells.map((cell) => (
                        <td key={cell.key}>
                          <ValueOf cell={cell.shown} />
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {more ? (
              <p className="ao-hint">
                Showing up to 20 rows and 12 columns. Enter a narrower range to see other cells.
              </p>
            ) : null}
            <p className="ao-hint">Restoring affects the whole workbook, including cells outside this range.</p>
            <Press says="Restore this version" look="main" onPress={onRestore} off={busy} />
          </div>
        )}
      </Loads>
    </Panel>
  )
}
