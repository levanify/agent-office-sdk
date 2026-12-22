import { useState, type ReactNode } from 'react'
import { Entry, Press, Question, Tick, usePart, useRead } from '@office/draw/editor'
import { readSpot, writeBox } from '../model/address.ts'
import { tabActions } from '../model/workbook.ts'
import { protections } from '../model/sheet-parts.ts'
import { dataBox, withSheet } from './command-edits.ts'
import { chosenCells } from './cells-entry.tsx'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { protectWorkbook, protectSheet, setArrayFormula, setSensitivityTable } from './raw-edits.ts'
import { sensitivityAt } from './sensitivity-here.ts'
import { fixedArrayEntry } from './fixed-array-entry.ts'
import { isOneCell } from './states/choosing.ts'

const close = (view: Open['view']): void => {
  view.openDialog(undefined)
}
const cancel = (view: Open['view']): ReactNode => (
  <Press
    says="Cancel"
    look="plain"
    onPress={() => {
      close(view)
    }}
  />
)
const isCell = (text: string): boolean => {
  const box = readSpot(text.trim().replaceAll('$', ''))?.box
  return box !== undefined && box.fromRow === box.toRow && box.fromColumn === box.toColumn
}
export function FixedArrayDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [existing] = useState(() => fixedArrayEntry(view.book, view.sheet, view.state.choice)),
    [range, setRange] = useState(() => existing?.range ?? chosenCells(view)),
    [text, setText] = useState(existing?.formula ?? '='),
    [cover, setCover] = useState(false)
  const formula = text.trim(),
    valid = range.trim() !== '' && formula.startsWith('=') && formula.length > 1
  const go = (): void => {
    close(view)
    edit(
      [setArrayFormula({ range: withSheet(view, range.trim()), formula, mayCover: cover })],
      'Set fixed array formula',
    )
  }
  return (
    <Question
      title="Fixed array formula"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Apply array" look="main" off={!valid} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        <Entry says="Result range" value={range} onChange={setRange} hint="C1:D2" />
        <Entry says="Array formula" value={text} onChange={setText} hint="=A1:B2*2" />
        <Tick says="Replace existing cell values" on={cover} onTurn={setCover} />
        <p className="ao-quiet">
          A fixed array fills the result range. To replace or clear an existing array, use its whole range.
        </p>
      </div>
    </Question>
  )
}
export function SensitivityDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [old] = useState(() => sensitivityAt(view)),
    [cells, setCells] = useState(
      () => old?.cells ?? (isOneCell(view.state.choice) ? writeBox(dataBox(view)) : chosenCells(view)),
    ),
    [across, setAcross] = useState(old?.across ?? ''),
    [down, setDown] = useState(old?.down ?? ''),
    [keep, setKeep] = useState(true)
  const inputs = [across, down].map((t) => t.trim()).filter((t) => t !== ''),
    ready = cells.trim() !== '' && inputs.length > 0 && inputs.every(isCell),
    input = (text: string): string | null => (text.trim() === '' ? null : withSheet(view, text))
  const go = (): void => {
    close(view)
    edit(
      [
        setSensitivityTable({
          ...(old === undefined || cells !== old.cells ? { range: withSheet(view, cells) } : {}),
          ...(old === undefined ? {} : { table: old.at }),
          rowInput: input(across),
          columnInput: input(down),
        }),
      ],
      old === undefined ? 'Make a sensitivity table' : 'Change the sensitivity table',
    )
  }
  const remove = (): void => {
    close(view)
    if (old !== undefined)
      edit([setSensitivityTable({ table: old.at, remove: true, keepNumbers: keep })], 'Remove the sensitivity table')
  }
  return (
    <Question
      title={old === undefined ? 'Make a sensitivity table' : 'Change the sensitivity table'}
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          {old === undefined ? null : <Press says="Remove it" look="plain" onPress={remove} />}
          <Press says={old === undefined ? 'Make it' : 'Save'} look="main" off={!ready} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        <Entry
          says="The whole table, with the values along its edges"
          value={cells}
          hint="E5:J12"
          onChange={setCells}
        />
        <div className="ao-pair">
          <Entry says="Values along the top go into" value={across} hint="B3" onChange={setAcross} />
          <Entry says="Values down the left go into" value={down} hint="B4" onChange={setDown} />
        </div>
        <p className="ao-quiet">
          With two inputs, the formula of the result stands in the corner. With one, leave the other empty, and put the
          formulas along the other edge
        </p>
        {old === undefined ? null : <Tick says="Keep the numbers when you remove it" on={keep} onTurn={setKeep} />}
      </div>
    </Question>
  )
}
export { CalculationDialog } from './calculation-dialog.tsx'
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
const tabs: Readonly<Record<(typeof tabActions)[number], string>> = {
  add: 'Add sheets',
  copy: 'Copy sheets',
  delete: 'Delete sheets',
  move: 'Reorder sheets',
  rename: 'Rename sheets',
  visibility: 'Hide or show sheets',
}
export function StructureDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view),
    policy = useRead(view.host, () => view.book.structure)
  const [allowed, setAllowed] = useState<readonly (typeof tabActions)[number][]>(policy?.allowed ?? [])
  const save = (on: boolean): void => {
    close(view)
    edit([protectWorkbook(on, on ? allowed : [])], on ? 'Protect workbook structure' : 'Unlock workbook structure')
  }
  if (policy?.managed === true)
    return (
      <Question
        title="Workbook structure"
        onLeave={() => {
          close(view)
        }}
        buttons={cancel(view)}
      >
        Ask the workbook owner to change the protection in Excel.
      </Question>
    )
  return (
    <Question
      title="Workbook structure"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          {policy === undefined ? null : (
            <Press
              says="Unlock"
              onPress={() => {
                save(false)
              }}
            />
          )}
          <Press
            says={policy === undefined ? 'Lock structure' : 'Save rules'}
            look="main"
            onPress={() => {
              save(true)
            }}
          />
        </>
      }
    >
      <div className="ao-stack">
        <p>Allow these tab actions while the workbook is locked</p>
        <div className="ao-protect-list">
          {tabActions.map((action) => (
            <Tick
              key={action}
              says={tabs[action]}
              on={allowed.includes(action)}
              onTurn={(yes) => {
                setAllowed(yes ? [...allowed, action] : allowed.filter((a) => a !== action))
              }}
            />
          ))}
        </div>
        <p className="ao-quiet">
          Editors can change these rules. Excel export locks all tab actions and leaves cell protection unchanged.
        </p>
      </div>
    </Question>
  )
}

export function ProtectDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const { sheet, sheetName: name } = usePart(view.followers, 'state', () => view.look),
    on = useRead(view.host, () => view.sheetOf(sheet).parts.protection !== null),
    [password, setPassword] = useState(''),
    [open, setOpen] = useState(() => (isOneCell(view.state.choice) ? '' : chosenCells(view))),
    [allowed, setAllowed] = useState<readonly (typeof protections)[number][]>([
      'selectLockedCells',
      'selectUnlockedCells',
    ])
  const go = (): void => {
    close(view)
    const key = password === '' ? {} : { password },
      cells = open
        .split(',')
        .map((c) => c.trim())
        .filter((c) => c !== '')
    edit(
      [
        protectSheet(
          name,
          on
            ? { on: false, ...key }
            : {
                on: true,
                ...key,
                allowed,
                ...(cells.length === 0 ? {} : { editable: cells.map((c) => withSheet(view, c)) }),
              },
        ),
      ],
      on ? `Take the protection off ${name}` : `Protect ${name}`,
    )
  }
  return (
    <Question
      title={on ? `${name} is protected` : `Protect ${name}`}
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says={on ? 'Take it off' : 'Protect'} look="main" onPress={go} />
        </>
      }
    >
      {on ? (
        <div className="ao-stack">
          <p className="ao-quiet">Locked cells cannot be changed while this is on</p>
          <label className="ao-field">
            Password, if it has one
            <input
              className="ao-input"
              type="password"
              autoComplete="off"
              value={password}
              onChange={(event) => {
                setPassword(event.currentTarget.value)
              }}
            />
          </label>
        </div>
      ) : (
        <div className="ao-stack">
          <Entry says="Cells that stay open" value={open} hint="B2:B20, D4" onChange={setOpen} />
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
            Password, if you want one
            <input
              className="ao-input"
              type="password"
              autoComplete="new-password"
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
      )}
    </Question>
  )
}
