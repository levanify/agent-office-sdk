import { readAs, filterScreen, filterView, type actions, type FilterView } from '@office/core'
import { Press, useRead } from '@office/draw/editor'
import { asked, beginWith, type NotDone } from '@office/draw/editor/effect'
import { useState, type ReactNode } from 'react'
import { Result, Schema } from 'effect'
import { quotedSheet, readSpot, writeBox, type Box } from '../model/address.ts'
import { areaIn } from '../model/boxes.ts'
import type { Open } from './panel-fields.tsx'
import type { PersonalFilter } from './personal-filters.ts'

const reply = Schema.Struct({
  session: Schema.String,
  sequence: Schema.Int.check(Schema.isGreaterThan(0)),
  screen: filterScreen,
})
type Command = Extract<(typeof actions.session.input.Type)['command'], { readonly action: 'spreadsheet.filterView' }>
interface Options extends Open {
  readonly box: Box
  readonly proposed: FilterView | undefined
  readonly activate: (choice: PersonalFilter) => void
}
export function AccountFilters({ view, box, proposed, activate }: Options): ReactNode {
  const [latest, setLatest] = useState<typeof reply.Type>()
  const [busy, setBusy] = useState(false)
  const [problem, setProblem] = useState('')
  const { allowed, id, revision, ready, sheetName } = useRead(
    view.host,
    ({ role, id, revision, connected, waiting, unfinished }) => ({
      sheetName: view.sheet.name,
      allowed: role === 'editor' || role === 'owner',
      id,
      revision,
      ready: connected && waiting === 0 && unfinished === 0,
    }),
  )
  if (!allowed) return null
  const action = 'spreadsheet.filterView'
  const report = ({ message }: NotDone): void => {
    setProblem(message)
    setBusy(false)
  }
  const ask = (command: Command): void => {
    setBusy(true)
    setProblem('')
    beginWith(
      asked(() => view.host.ask('session', { id, command }, reply)),
      (result) => {
        setLatest(result)
        setBusy(false)
      },
      report,
    )
  }
  const disabled = busy || !ready
  const current =
    latest === undefined
      ? undefined
      : ({ action, session: latest.session, sequence: latest.sequence, revision: latest.screen.revision } as const)
  const screen = latest?.screen
  const stale = screen !== undefined && screen.revision !== revision
  const replace = screen?.views.some((item) => item.view.name === proposed?.name) === true
  const save = (): void => {
    if (proposed === undefined || current === undefined) return
    ask({
      ...current,
      step: 'save',
      place: quotedSheet(view.sheet.name) + '!' + writeBox(box),
      view: proposed,
      ...(replace ? { replace: true as const } : {}),
    })
  }
  return (
    <div className="ao-stack">
      <div className="ao-level">
        <Press
          says={screen === undefined ? 'Account views' : 'Refresh account views'}
          look="plain"
          off={disabled}
          onPress={() => {
            ask({ action, step: 'inspect' })
          }}
        />
        {screen === undefined ? null : (
          <Press
            says={replace ? 'Replace saved ' + proposed?.name : 'Save to account'}
            look="plain"
            off={disabled || stale || proposed === undefined}
            onPress={save}
          />
        )}
      </div>
      {problem !== '' ? <p role="alert">{problem}</p> : null}
      {!ready || stale ? (
        <p role="status">
          {!ready
            ? 'Wait for the workbook to sync before using saved filters.'
            : 'The workbook changed. Refresh your account views.'}
        </p>
      ) : null}
      {screen === undefined || current === undefined ? null : (
        <>
          <p>Personal to your account. Apply a saved view to use it in this tab.</p>
          {screen.views.map(({ view: filter, place }) => {
            const spot = place === undefined ? undefined : readSpot(place)
            const wanted = readAs(filterView, filter)
            const range = spot?.sheet === sheetName ? spot.box : undefined
            return (
              <div className="ao-level" key={filter.name}>
                <span>{place ?? 'Range unavailable'}</span>
                <Press
                  says={'Apply saved ' + filter.name}
                  off={disabled || stale || range === undefined || Result.isFailure(wanted)}
                  onPress={(): void => {
                    const area = range === undefined ? undefined : areaIn(view.sheet, range)
                    if (area !== undefined && Result.isSuccess(wanted)) activate({ area, view: wanted.success })
                  }}
                />
                <Press
                  says={'Remove saved ' + filter.name}
                  look="plain"
                  off={disabled || stale}
                  onPress={() => {
                    ask({ ...current, step: 'remove', name: filter.name })
                  }}
                />
              </div>
            )
          })}
          <div className="ao-pair">
            <Press
              says="Undo account change"
              off={disabled || stale || !screen.canUndo}
              onPress={() => {
                ask({ ...current, step: 'undo' })
              }}
            />
            <Press
              says="Redo account change"
              off={disabled || stale || !screen.canRedo}
              onPress={() => {
                ask({ ...current, step: 'redo' })
              }}
            />
          </div>
        </>
      )}
    </div>
  )
}
