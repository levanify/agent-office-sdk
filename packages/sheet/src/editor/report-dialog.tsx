import { useState, type ReactNode } from 'react'
import { Entry, Press, Question, usePart, useRead } from '@office/draw/editor'
import { reportForm, reportHere, resultsWith, withDraft, withoutDraft, type ReportDrafts } from './report-here.ts'
import { ReportRun } from './report-run.ts'
import type { SheetView } from './sheet-view.ts'

function short(text: string): string {
  if (text === '') return 'an empty cell'
  return text.length > 40 ? text.slice(0, 40) + '…' : text
}
function waitsFor(isSaving: boolean, isConnected: boolean): string | undefined {
  if (isSaving)
    return isConnected
      ? 'Saving this report.'
      : 'The connection is lost. This form stays open until the report is saved or refused.'
  return isConnected ? undefined : 'You are offline, so the report cannot run now. Your inputs stay here.'
}
interface Checked {
  readonly version: number
  readonly shown: readonly string[] | undefined
}
export function ReportDialog({
  view,
  message,
  leave,
}: {
  readonly view: SheetView
  readonly message: string
  readonly leave: () => void
}): ReactNode {
  const [run] = useState(() => new ReportRun(view, leave)),
    ran = usePart(run.followers, 'run', () => run.state),
    [drafts, setDrafts] = useState<ReportDrafts>(new Map()),
    [checked, setChecked] = useState<Checked>()
  const { inputs, results, changes, problem, moved, lost, version, revision, connected } = useRead(
    view.host,
    (file) => ({
      ...reportForm(view.book, reportHere(view.book, view.names, view.sheet.id), drafts),
      version: file.version,
      revision: file.revision,
      connected: file.connected,
    }),
  )
  const off =
      ran.kind === 'saving' || changes.length === 0 || problem !== undefined || moved.length > 0 || lost.length > 0,
    fresh = checked?.version === version ? checked : undefined,
    waits = waitsFor(ran.kind === 'saving', connected)
  const check = (): void => {
    const here = reportHere(view.book, view.names, view.sheet.id)
    setChecked({ version, shown: resultsWith(view.book, here.results, changes) })
  }
  const change = (next: ReportDrafts): void => {
    setChecked(undefined)
    setDrafts(next)
    run.inputsChanged()
  }
  const go = (): void => {
    run.send({ changes, revision })
  }
  return (
    <Question
      title="Run a report"
      onLeave={run.leave}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={run.leave} />
          <Press says="Check results" look="plain" off={off || results.length === 0} onPress={check} />
          <Press says="Run report" look="main" off={off || !connected} onPress={go} />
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
              const from = drafts.get(input.name)?.from ?? input.text
              change(withDraft(drafts, input.name, { text, from }))
            }}
          />
        ))}
        {moved.map(({ name, now, mine }) => (
          <div key={name} role="alert">
            <p>
              {name} changed in the workbook to {short(now)} while this form was open. You typed {short(mine)}.
            </p>
            <Press
              says={`Use ${short(now)}`}
              look="plain"
              onPress={() => {
                change(withoutDraft(drafts, name))
              }}
            />{' '}
            <Press
              says={`Keep ${short(mine)}`}
              look="plain"
              onPress={() => {
                change(withDraft(drafts, name, { text: mine, from: now }))
              }}
            />
          </div>
        ))}
        {lost.map(({ name, why }) => (
          <div key={name} role="alert">
            <p>
              {name} {why}, so this report cannot change it.
            </p>
            <Press
              says={`Leave out ${name}`}
              look="plain"
              onPress={() => {
                change(withoutDraft(drafts, name))
              }}
            />
          </div>
        ))}
        {problem === undefined ? null : <p role="alert">{problem}</p>}
        {waits === undefined ? null : <p role="status">{waits}</p>}
        {ran.kind === 'refused' ? (
          <div role="alert">
            <p>The report was not run. {ran.message}</p>
            {ran.allows === undefined ? null : (
              <Press
                says="Do it anyway"
                look="plain"
                off={off}
                onPress={() => {
                  run.send({ changes, revision, allowed: ran.allows })
                }}
              />
            )}
          </div>
        ) : null}
        {results.length === 0 ? (
          <p className="ao-quiet">Name a cell with a formula to see its result here before you run the report.</p>
        ) : (
          <table className="ao-results" aria-label="Report results">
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
        <p className="ao-quiet">{message}</p>
      </div>
    </Question>
  )
}
