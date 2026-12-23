import { useState, type ReactNode } from 'react'
import { IconPress, Panel, Press } from '@office/draw/editor'
import { Papers } from '../connection/papers.ts'
import { Loads } from '../controls/loads.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { useMoments } from '../hooks/moment.ts'
import { ValueOf } from './change-value.tsx'
import { isByAgent } from './history-groups.ts'

interface Shown {
  readonly id: string
  readonly revision: number
  readonly onClose: () => void
  readonly onBack: () => void
}
export function ValueHistory({ id, revision, onClose, onBack }: Shown): ReactNode {
  const [input, setInput] = useState(''),
    [place, setPlace] = useState(''),
    [after, setAfter] = useState('')
  const { papers } = useConnection(),
    moments = useMoments()
  const key = `${id} ${revision} ${after} ${place}`
  return (
    <Panel title="Cell history" onClose={onClose}>
      <div className="ao-panel-part ao-compare-head">
        <IconPress says="Back to the history" icon="left" onPress={onBack} />
        <span>Values through version {revision}</span>
      </div>
      <div className="ao-panel-part">
        <label>
          Cell address
          <input
            value={input}
            placeholder="Sheet1!B2"
            onChange={(e) => {
              setInput(e.currentTarget.value)
            }}
          />
        </label>
        <Press
          says="Show changes"
          off={input.trim() === ''}
          onPress={() => {
            setPlace(input.trim())
            setAfter('')
          }}
        />
      </div>
      {place === '' ? null : (
        <Loads from={Papers.savedOf(papers).values.of(key)} says="Reading cell changes">
          {({ changes, next }) => (
            <div className="ao-panel-part">
              <h3>{place}</h3>
              {changes.length === 0 ? (
                <p className="ao-hint">No changes in this group of versions.</p>
              ) : (
                <ol className="ao-history">
                  {changes.map(({ id, revision, at, cellChange, by, via }) =>
                    cellChange === undefined ? null : (
                      <li key={id}>
                        <h3>
                          {isByAgent(via) ? `An agent for ${by}` : by} · {moments.day(at)} {moments.time(at)}
                        </h3>
                        <p>
                          Version {revision} · {cellChange.place}
                        </p>
                        <div className="ao-before">
                          <span>Before</span>
                          <ValueOf cell={cellChange.before} />
                        </div>
                        <div className="ao-after">
                          <span>After</span>
                          <ValueOf cell={cellChange.after} />
                        </div>
                      </li>
                    ),
                  )}
                </ol>
              )}
              {next === undefined ? null : (
                <Press
                  says="Earlier changes"
                  onPress={() => {
                    setAfter(next)
                  }}
                />
              )}
              {after === '' ? null : (
                <Press
                  says="Most recent changes"
                  onPress={() => {
                    setAfter('')
                  }}
                />
              )}
            </div>
          )}
        </Loads>
      )}
    </Panel>
  )
}
