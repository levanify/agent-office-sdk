import { ExpressionPanel } from './expression-panel.tsx'
import { WatchList } from './watch-list.tsx'
import { useState, type ReactNode } from 'react'
import { Empty, Part, Press, usePart, usePartOfFile, useRead } from '@office/draw/editor'
import type { Open } from './panel-fields.tsx'
import { oneCell, sameSpot } from './states/choosing.ts'
import { stepHere, stepNow, type Step, type StepNow } from './trace-step.ts'
import type { Traced } from './tracing.ts'

const most = 200
function Cells({ view, list }: Open & { readonly list: readonly Traced[] }): ReactNode {
  const [shown, show] = useState(most)
  return (
    <div className="ao-list">
      {list.slice(0, shown).map((t) => (
        <button
          key={t.address}
          type="button"
          className="ao-jump"
          onClick={() => {
            view.goTo(t.sheet, {
              from: { row: t.box.fromRow, column: t.box.fromColumn },
              to: { row: t.box.toRow, column: t.box.toColumn },
              whole: 'cells',
            })
          }}
        >
          <b>{t.address}</b>
          <em>{t.shown === '' ? 'Empty' : t.shown}</em>
          {t.label === '' ? null : <span>{t.label}</span>}
        </button>
      ))}
      {list.length > shown ? (
        <Press
          says={`Show more (${list.length - shown} remaining)`}
          look="plain"
          onPress={() => {
            show(shown + most)
          }}
        />
      ) : null}
    </div>
  )
}
export function TracePanel({ view }: Open): ReactNode {
  const choice = usePart(view.followers, 'state', () => view.state.choice),
    sheet = usePart(view.followers, 'state', () => view.sheet.id),
    version = usePartOfFile(view.host, (v) => v.version),
    [trail, setTrail] = useState<readonly Step[]>([]),
    last = trail.at(-1)
  const step = useRead(view.host, () => (last === undefined ? undefined : stepNow(view, last))),
    elsewhere = step === undefined || step.sheet !== sheet || !sameSpot(step.at, choice.active)
  const look = (next: Step): void => {
    view.waiting.findUsers(view.book, next.sheet, next.at, (users) => {
      setTrail((now) => now.map((s) => (s === next ? { ...s, users } : s)))
    })
  }
  const trace = (): void => {
    const next = stepHere(view)
    setTrail([...trail, next])
    look(next)
  }
  const again = (): void => {
    if (last === undefined) return
    const next = { ...last, version }
    setTrail([...trail.slice(0, -1), next])
    look(next)
  }
  const go = (to: StepNow | undefined): void => {
    if (to !== undefined) view.goTo(to.sheet, oneCell(to.at).picks[0])
  }
  const back = (): void => {
    const rest = trail.slice(0, -1),
      before = rest.at(-1)
    setTrail(rest)
    go(before === undefined ? undefined : stepNow(view, before))
  }
  return (
    <>
      <WatchList view={view} />
      <div className="ao-panel-part">
        <div className="ao-row">
          <Press says="Trace the chosen cell" look={elsewhere ? 'main' : 'plain'} off={!elsewhere} onPress={trace} />
          {trail.length > 1 ? <Press says="Back" look="plain" onPress={back} /> : null}
        </div>
      </div>
      {last === undefined ? (
        <Empty>See which cells a result comes from, and which cells use it</Empty>
      ) : step === undefined ? (
        <Empty>This cell is no longer in the file</Empty>
      ) : (
        <>
          <Part title={step.address}>
            <p className="ao-code">{step.formula === '' ? 'This cell is empty' : step.formula}</p>
            {step.state === undefined ? null : <p className="ao-quiet">{step.state}</p>}
            {elsewhere ? (
              <Press
                says="Go back to this cell"
                look="plain"
                onPress={() => {
                  go(step)
                }}
              />
            ) : null}
          </Part>
          {step.evaluation === undefined ? null : (
            <ExpressionPanel key={step.address + ' ' + version} evaluation={step.evaluation} />
          )}
          <Part title="It uses">
            {step.inputs.length === 0 ? (
              <p className="ao-quiet">No other cells</p>
            ) : (
              <Cells view={view} list={step.inputs} />
            )}
          </Part>
          <Part title="Used by">
            {step.users === undefined ? (
              <p className="ao-quiet">Looking</p>
            ) : step.users.length === 0 ? (
              <p className="ao-quiet">No formula uses it</p>
            ) : (
              <Cells view={view} list={step.users} />
            )}
            {step.users === undefined || last.version === version ? null : (
              <>
                <p className="ao-quiet">The file has changed since this list was made</p>
                <Press says="Look again" look="plain" onPress={again} />
              </>
            )}
          </Part>
        </>
      )}
    </>
  )
}
