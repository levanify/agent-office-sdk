import { useState, type ReactNode } from 'react'
import { Entry, Press, Question, Tick, usePart, useRead } from '@office/draw/editor'
import { protections } from '../model/sheet-parts.ts'
import { withSheet } from './command-edits.ts'
import { chosenCells } from './cells-entry.tsx'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { RangeDialog } from './range-dialog.tsx'
import type { PersonId } from '@office/core'
import { protectSheet } from './raw-edits.ts'
import { isOneCell } from './states/choosing.ts'

const allowedNames: Readonly<Record<(typeof protections)[number], string>> = {
  selectLockedCells: 'Choose locked cells',
  selectUnlockedCells: 'Choose open cells',
  formatCells: 'Format cells',
  formatColumns: 'Change columns',
  formatRows: 'Change rows',
  insertColumns: 'Insert columns',
  insertRows: 'Insert rows',
  insertHyperlinks: 'Add links',
  deleteColumns: 'Delete columns',
  deleteRows: 'Delete rows',
  sort: 'Sort',
  autoFilter: 'Use filters',
  pivotTables: 'Use pivot tables',
  objects: 'Change drawings',
  scenarios: 'Change scenarios',
}
export function ProtectDialog({ view }: Open): ReactNode {
  const [members, setMembers] = useState<readonly { readonly id: PersonId; readonly name: string }[]>()
  const [loading, setLoading] = useState(false)
  const directory = useRead(view.host, ({ role, connected }) =>
    role === 'owner' && connected ? view.host.memberDirectory : undefined,
  )
  const edit = useEditAsOpened(view)
  const { sheet, sheetName: name } = usePart(view.followers, 'state', () => view.look)
  const policy = useRead(view.host, () => view.sheetOf(sheet).parts.protection)
  const on = policy !== null
  const [password, setPassword] = useState('')
  const [open, setOpen] = useState(() => (on || isOneCell(view.state.choice) ? '' : chosenCells(view)))
  const [allowed, setAllowed] = useState<readonly (typeof protections)[number][]>(
    policy?.allowed ?? ['selectLockedCells', 'selectUnlockedCells'],
  )
  if (directory !== undefined && members !== undefined) return <RangeDialog view={view} members={members} />
  const manage = (): void => {
    if (directory === undefined) return
    setLoading(true)
    const report = (error: unknown): void => {
      setLoading(false)
      view.refuse(
        'Range access',
        error instanceof Error ? error.message : 'Could not load the current members. Try again.',
      )
    }
    void directory().then(setMembers, report)
  }
  const save = (protect: boolean): void => {
    const key = password === '' ? {} : { password }
    const cells = open
      .split(',')
      .map((c) => c.trim())
      .filter((c) => c !== '')
    const change = protectSheet(
      name,
      protect
        ? {
            on: true,
            ...key,
            allowed,
            ...(cells.length === 0 ? {} : { editable: cells.map((c) => withSheet(view, c)) }),
          }
        : { on: false, ...key },
    )
    view.openDialog(undefined)
    edit([change], protect ? `Protect ${name}` : `Take the protection off ${name}`)
  }
  return (
    <Question
      title={on ? `${name} is protected` : `Protect ${name}`}
      onLeave={() => {
        view.openDialog(undefined)
      }}
      buttons={
        <>
          <Press
            says="Cancel"
            look="plain"
            onPress={() => {
              view.openDialog(undefined)
            }}
          />
          {on ? (
            <Press
              says="Take it off"
              look="plain"
              onPress={() => {
                save(false)
              }}
            />
          ) : null}
          <Press
            says={on ? 'Save rules' : 'Protect'}
            look="main"
            onPress={() => {
              save(true)
            }}
          />
        </>
      }
    >
      <div className="ao-stack">
        {directory === undefined ? null : (
          <Press says="Manage range access" off={loading} onPress={manage} look="plain" />
        )}
        {on ? <p className="ao-quiet">Cells already unlocked stay open when you save.</p> : null}
        <Entry
          says={on ? 'Additional cells to unlock' : 'Cells that stay open'}
          value={open}
          hint="B2:B20, D4"
          onChange={setOpen}
        />
        <div className="ao-protect-list">
          {protections.map((p) => (
            <Tick
              key={p}
              says={allowedNames[p]}
              on={allowed.includes(p)}
              onTurn={(yes) => {
                setAllowed(yes ? [...allowed, p] : allowed.filter((a) => a !== p))
              }}
            />
          ))}
        </div>
        <label className="ao-field">
          {on ? 'Password, if it has one' : 'Password, if you want one'}
          <input
            className="ao-input"
            type="password"
            autoComplete={on ? 'off' : 'new-password'}
            value={password}
            onChange={(event) => {
              setPassword(event.currentTarget.value)
            }}
          />
        </label>
        <p className="ao-quiet">
          This stops changes by mistake. It does not hide anything, and nobody can find the password for you
        </p>
      </div>
    </Question>
  )
}
