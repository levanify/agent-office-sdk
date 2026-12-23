import { useState, type ReactNode } from 'react'
import { Entry, Press, Question, useRead } from '@office/draw/editor'
import { cancel, close, type Open } from './panel-fields.tsx'
import { recalculate, setCells } from './raw-edits.ts'
import { reportForm, reportHere, resultsWith } from './report-here.ts'

interface Checked {
  readonly version: number
  readonly shown: readonly string[] | undefined
}
export function ReportDialog({ view }: Open): ReactNode {
  const [drafts, setDrafts] = useState<ReadonlyMap<string, string>>(new Map()),
    [checked, setChecked] = useState<Checked>()
  const { inputs, results, changes, problem, version } = useRead(view.host, (file) => ({
    ...reportForm(view.book, reportHere(view.book, view.names, view.sheet.id), drafts),
    version: file.version,
  }))
  const off = changes.length === 0 || problem !== undefined,
    fresh = checked?.version === version ? checked : undefined
  const check = (): void => {
    const here = reportHere(view.book, view.names, view.sheet.id)
    setChecked({ version, shown: resultsWith(view.book, here.results, changes) })
  }
  const go = (): void => {
    const edits = [...changes.map(({ at, value }) => setCells(at, [[value]], true)), recalculate(false)]
    if (view.edit(edits, 'Run report')) close(view)
  }
  return (
    <Question
      title="Run a report"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Check results" off={off || results.length === 0} onPress={check} />
          <Press says="Run report" look="main" off={off} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        {inputs.length === 0 ? (
          <p>Name the input cells of this workbook first. Each named cell without a formula becomes an input here.</p>
        ) : null}
        {inputs.map((input) => (
          <Entry
            key={input.name}
            says={input.name}
            hint={input.at}
            value={input.text}
            onChange={(text) => {
              setChecked(undefined)
              setDrafts(new Map([...drafts, [input.name, text]]))
            }}
          />
        ))}
        {problem === undefined ? null : <p role="alert">{problem}</p>}
        {results.length === 0 ? (
          <p className="ao-quiet">Name a cell with a formula to see its result here before you run the report.</p>
        ) : (
          <table aria-label="Report results">
            <thead>
              <tr>
                <th scope="col">Result</th>
                <th scope="col">Now</th>
                <th scope="col">With these inputs</th>
              </tr>
            </thead>
            <tbody>
              {results.map(({ name, now }, i) => (
                <tr key={name}>
                  <th scope="row">{name}</th>
                  <td>{now}</td>
                  <td>{fresh?.shown?.[i] ?? 'Not checked'}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
        {fresh !== undefined && fresh.shown === undefined ? (
          <p role="alert">Some numbers are not calculated yet. Calculate again, then check the results.</p>
        ) : null}
        <p className="ao-quiet">
          Checking changes nothing in the file. Running writes the inputs and calculates again as one change that you
          can undo.
        </p>
      </div>
    </Question>
  )
}
