import { registrationOf } from '../read/named-functions.ts'
import { ImportFunction } from './import-function.tsx'
import { RegisterForm } from './register-form.tsx'
import { versionedFunction } from '../calculator/named-in.ts'
import { useState, type ReactNode } from 'react'
import { Empty, Entry, IconPress, Part, Press, Tick, usePart, usePartOfFile, useRead } from '@office/draw/editor'
import type { DefinedName } from '../model/workbook.ts'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { fixedAddressOf, scopeOf } from './named-cells.ts'
import { deleteName, setName } from './raw-edits.ts'
import { currentPick } from './states/choosing.ts'

const most = 300
function NameForm({
  view,
  initialName,
  onDone,
}: Open & { readonly initialName: DefinedName | undefined; readonly onDone: () => void }): ReactNode {
  const edit = useEditAsOpened(view)
  const sheetName = usePart(view.followers, 'state', () => view.sheet.name),
    [text, setText] = useState(initialName?.name ?? ''),
    [means, setMeans] = useState(() =>
      initialName === undefined
        ? `=${fixedAddressOf(view.sheet, currentPick(view.state.choice))}`
        : `=${writeFormula(loadFormula(initialName.means), { book: view.book, sheet: view.sheet }).replace(/^=/, '')}`,
    ),
    [own, setOwn] = useState(false)
  const collision = useRead(
    view.host,
    ({ reader }) =>
      initialName === undefined &&
      reader.names.some(
        (entry) =>
          entry.sheet === (own ? view.sheet.id : undefined) && entry.name.toLowerCase() === text.trim().toLowerCase(),
      ),
  )
  const save = (): void => {
    const scope = initialName === undefined ? (own ? { sheet: sheetName } : {}) : scopeOf(view, initialName)
    if (
      edit(
        [setName(text.trim(), means.trim(), initialName === undefined ? { ...scope, onConflict: 'refuse' } : scope)],
        initialName === undefined ? `Name cells ${text}` : `Change the name ${text}`,
      )
    )
      onDone()
  }
  return (
    <Part title={initialName === undefined ? 'New name' : `Change ${initialName.name}`}>
      {initialName === undefined ? (
        <Entry says="Name" value={text} hint="Growth" onChange={setText} />
      ) : (
        <p>{initialName.name}</p>
      )}
      {collision ? (
        <p role="status">That name is in use. Choose another name or change the existing definition.</p>
      ) : null}
      <Entry says="Cells or formula" value={means} onChange={setMeans} />
      {initialName === undefined ? <Tick says={`Only on ${sheetName}`} on={own} onTurn={setOwn} /> : null}
      <div className="ao-panel-buttons">
        <Press says="Cancel" look="plain" onPress={onDone} />
        <Press
          says={initialName === undefined ? 'Add' : 'Save'}
          look="main"
          off={collision || text.trim() === '' || means.trim() === ''}
          onPress={save}
        />
      </div>
    </Part>
  )
}
export function NamesPanel({ view }: Open): ReactNode {
  const names = usePartOfFile(view.host, (v) => v.reader.names),
    may = usePart(view.followers, 'state', () => view.canEdit),
    [search, setSearch] = useState(''),
    [form, setForm] = useState<DefinedName | 'new' | 'register' | 'import'>(),
    { sheet } = usePart(view.followers, 'state', () => view.look)
  const shown = useRead(view.host, ({ reader }) =>
      names
        .filter((n) => !n.hidden && n.name.toLowerCase().includes(search.toLowerCase()))
        .map((name, i) => ({
          name,
          registration: i < most ? registrationOf(name) : undefined,
          at: i < most ? view.names.boxOf(name) : undefined,
          means:
            i < most
              ? writeFormula(loadFormula(name.means), { book: reader, sheet: view.sheetOf(sheet) }).replace(/^=/, '')
              : '',
          on: name.sheet === undefined ? undefined : view.sheetOf(name.sheet).name,
        })),
    ),
    counted = new Intl.NumberFormat('en').format(shown.length)
  return (
    <>
      {form === 'import' ? (
        <ImportFunction
          view={view}
          onDone={() => {
            setForm(undefined)
          }}
        />
      ) : form === 'register' ? (
        <RegisterForm
          view={view}
          onDone={() => {
            setForm(undefined)
          }}
        />
      ) : form === undefined ? (
        <div className="ao-panel-part">
          <Press
            says="Name the chosen cells"
            look="plain"
            off={!may}
            onPress={() => {
              setForm('new')
            }}
          />
          <Press
            says="Import function"
            look="plain"
            off={!may || !view.can('setName')}
            onPress={() => {
              setForm('import')
            }}
          />
          <Press
            says="Register function"
            look="plain"
            off={!may}
            onPress={() => {
              setForm('register')
            }}
          />
        </div>
      ) : (
        <NameForm
          key={form === 'new' ? 'new' : `${form.sheet ?? ''} ${form.name}`}
          view={view}
          initialName={form === 'new' ? undefined : form}
          onDone={() => {
            setForm(undefined)
          }}
        />
      )}
      <div className="ao-panel-part">
        <input
          className="ao-input"
          type="search"
          placeholder="Search names"
          aria-label="Search names"
          value={search}
          onChange={(event) => {
            setSearch(event.currentTarget.value)
          }}
        />
        {shown.length === 0 ? (
          <Empty>{names.length === 0 ? 'No names yet' : 'No name fits'}</Empty>
        ) : (
          <p className="ao-quiet">
            {counted} {shown.length === 1 ? 'name' : 'names'}
          </p>
        )}
        <ul className="ao-list">
          {shown.slice(0, most).map(({ name: n, at, means, on, registration }) => (
            <li key={`${n.sheet ?? ''} ${n.name}`} className="ao-listed">
              <button
                type="button"
                className="ao-jump"
                disabled={at === undefined}
                onClick={() => {
                  if (at !== undefined)
                    view.goTo(at.sheet, {
                      from: { row: at.box.fromRow, column: at.box.fromColumn },
                      to: { row: at.box.toRow, column: at.box.toColumn },
                      whole: 'cells',
                    })
                }}
              >
                <b>{n.name}</b>
                {registration === undefined ? (
                  <span>{means.includes('#REF!') ? 'Its cells are gone' : means}</span>
                ) : (
                  <>
                    <span>
                      {registration.parameters.map((p) => p.name + ' ' + p.type).join(', ')} → {registration.returns}
                    </span>
                    {registration.functions.length === 0 ? null : <em>Uses {registration.functions.join(', ')}</em>}
                  </>
                )}
                {on === undefined ? null : <em>{on}</em>}
              </button>
              <IconPress
                says={`Change ${n.name}`}
                icon="settings"
                off={!may || versionedFunction(n.name)}
                onPress={() => {
                  setForm(n)
                }}
              />
              <IconPress
                says={`Delete ${n.name}`}
                icon="bin"
                off={!may}
                onPress={() => {
                  view.edit([deleteName(n.name, scopeOf(view, n))], `Delete the name ${n.name}`)
                }}
              />
            </li>
          ))}
        </ul>
        {shown.length > most ? <p className="ao-quiet">These are the first {most}. Search to find the others</p> : null}
      </div>
    </>
  )
}
