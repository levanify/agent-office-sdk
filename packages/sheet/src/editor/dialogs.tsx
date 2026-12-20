import { largest } from '../model/extremes.ts'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Press, Question, Tick, usePart, useRead } from '@office/draw/editor'
import { columnLetters, writeBox } from '../model/address.ts'
import { addressOfBox, dataBox, hasHeadings } from './command-edits.ts'
import { pasteHere } from './copying.ts'
import { functionHelp } from './function-help.data.ts'
import { FileLinkDialog, OutsideDialog, SourceDialog } from './file-dialogs.tsx'
import { ChartDialog, GoalDialog, LinkDialog } from './further-dialogs.tsx'
import { CalculationDialog, FixedArrayDialog, ProtectDialog, SensitivityDialog } from './model-dialogs.tsx'
import { useBegun, useEditAsOpened, type Open } from './panel-fields.tsx'
import { setSize, sort, type LineKind, type PasteHow } from './raw-edits.ts'
import { shownText } from './read-aloud.ts'
import type { DialogName } from './sheet-view.ts'
import { boxOfPick, currentPick } from './states/choosing.ts'
import { fieldOf } from './states/sheet-editor.ts'

const close = (view: Open['view']): void => { view.openDialog(undefined) }
const cancel = (view: Open['view']): ReactNode => <Press says="Cancel" look="plain" onPress={() => { close(view) }} />
interface Level { readonly id: number; readonly column: string; readonly way: 'up' | 'down'; readonly part?: 'value' | 'fill' | 'font'; readonly colour?: string }
function SortDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [box] = useState(() => dataBox(view)), [headings, setHeadings] = useState(() => hasHeadings(view, box)), columns = Array.from({ length: Math.min(200, box.toColumn - box.fromColumn + 1) }, (_, i) => box.fromColumn + i)
  const [levels, setLevels] = useState<readonly Level[]>(() => [{ id: 0, column: columnLetters(Math.min(box.toColumn, Math.max(box.fromColumn, view.state.choice.active.column))), way: 'up' }])
  const options = columns.map((c) => { const named = headings ? shownText(view, box.fromRow, c) : ''; return { value: columnLetters(c), says: named === '' ? `Column ${columnLetters(c)}` : named } }), change = (id: number, to: Partial<Level>): void => { setLevels(levels.map((l) => (l.id === id ? { ...l, ...to } : l))) }
  const go = (): void => { close(view); edit([sort(addressOfBox(view, box), levels.map((l) => ({ column: l.column, descending: l.way === 'down', ...l.part === 'fill' ? { fill: l.colour ?? '#ffc000' } : l.part === 'font' ? { font: l.colour ?? '#ffc000' } : {} })), headings)], 'Sort') }
  return <Question title={`Sort ${writeBox(box)}`} onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Sort" look="main" onPress={go} /></>}>
    <Tick says="The first row holds headings" on={headings} onTurn={setHeadings} />
    <div className="ao-levels">{levels.map((l, i) => {
      const part = l.part ?? 'value', byColour = part !== 'value'
      return <div key={l.id} className="ao-stack">
        <div className="ao-level">
          <Chosen says={i === 0 ? 'Sort by' : 'Then by'} value={l.column} options={options} onChoose={(column) => { change(l.id, { column }) }} />
          <Chosen says="Order" value={l.way} options={[{ value: 'up', says: byColour ? 'Matches first' : 'Small to large' }, { value: 'down', says: byColour ? 'Matches last' : 'Large to small' }]} onChoose={(way) => { change(l.id, { way }) }} />
          <Press says="Remove" look="plain" off={levels.length === 1} onPress={() => { setLevels(levels.filter((x) => x.id !== l.id)) }} />
        </div>
        <div className="ao-pair">
          <Chosen says="Sort on" value={part} options={[{ value: 'value', says: 'Value' }, { value: 'fill', says: 'Saved fill colour' }, { value: 'font', says: 'Saved font colour' }]} onChoose={(part) => { change(l.id, { part }) }} />
          {byColour ? <label className="ao-field">Match colour<input type="color" value={l.colour ?? '#ffc000'} onChange={(event) => { change(l.id, { colour: event.currentTarget.value }) }} /></label> : null}
        </div>
      </div>
    })}</div>
    <Press says="Add a column" icon="plus" off={levels.length >= columns.length} onPress={() => { setLevels([...levels, { id: largest(levels.map((l) => l.id), 0) + 1, column: columnLetters(columns.find((c) => !levels.some((l) => l.column === columnLetters(c))) ?? box.fromColumn), way: 'up' }]) }} />
  </Question>
}
function FunctionsDialog({ view }: Open): ReactNode {
  const [search, setSearch] = useState(''), [chosen, setChosen] = useState<string>(), list = Object.entries(functionHelp).filter(([name, [, says]]) => `${name} ${says}`.toLowerCase().includes(search.toLowerCase())).sort(([a], [b]) => (a.startsWith(search.toUpperCase()) === b.startsWith(search.toUpperCase()) ? a.localeCompare(b) : a.startsWith(search.toUpperCase()) ? -1 : 1)), now = chosen ?? list[0]?.[0], help = list.find(([name]) => name === now)
  const insert = (name: string): void => { close(view); const field = fieldOf(view.state); if (field === undefined) { const text = `=${name}()`; view.typing.typeIn(text, 'cell', text.length - 1) } else { view.send({ kind: 'type', with: { kind: 'swap', start: field.from, end: field.to, text: `${name}(` } }); view.takeKeys() } }
  return <Question title="Functions" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Use it" look="main" off={now === undefined} onPress={() => { if (now !== undefined) insert(now) }} /></>}>
    <input className="ao-input ao-wide" type="search" aria-label="Search functions" placeholder="Search by name or by what it does" value={search} onChange={(event) => { setSearch(event.currentTarget.value); setChosen(undefined) }} onKeyDown={(event) => { if (event.key === 'Enter' && now !== undefined) { event.preventDefault(); insert(now) } }} />
    <div className="ao-function-list" role="listbox" aria-label="Functions">{list.map(([name]) => <button key={name} type="button" role="option" aria-selected={name === now} className="ao-item" onClick={() => { setChosen(name) }} onDoubleClick={() => { insert(name) }}>{name}</button>)}</div>
    {help === undefined ? <p className="ao-quiet">No function fits</p> : <p className="ao-function-help"><b>{help[0]}({help[1][0]})</b>{help[1][1]}</p>}
  </Question>
}
const parts = [{ value: 'everything', says: 'Everything' }, { value: 'values', says: 'Values' }, { value: 'formulas', says: 'Formulas' }, { value: 'formats', says: 'Formats' }] as const
const sums = [{ value: 'none', says: 'Nothing' }, { value: 'add', says: 'Add' }, { value: 'subtract', says: 'Subtract' }, { value: 'multiply', says: 'Multiply' }, { value: 'divide', says: 'Divide' }] as const
function PasteDialog({ view }: Open): ReactNode {
  const { since } = useBegun(view), [what, setWhat] = useState<(typeof parts)[number]['value']>('everything'), [sum, setSum] = useState<(typeof sums)[number]['value']>('none'), [skipBlanks, setSkip] = useState(false), [swap, setSwap] = useState(false), [visibleOnly, setVisible] = useState(false)
  const how: PasteHow = { what, ...(sum === 'none' ? {} : { combine: sum }), ...(skipBlanks ? { skipBlanks } : {}), ...(swap ? { swap } : {}), ...(visibleOnly ? { visibleOnly } : {}) }
  return <Question title="Paste" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Paste" look="main" onPress={() => { close(view); pasteHere(view, how, since) }} /></>}>
    <div className="ao-pair"><Chosen says="What to paste" value={what} options={parts} onChoose={setWhat} /><Chosen says="With the numbers already there" value={sum} options={sums} onChoose={setSum} /></div>
    <div><Tick says="Skip empty cells" on={skipBlanks} onTurn={setSkip} /><Tick says="Swap rows and columns" on={swap} onTurn={setSwap} /><Tick says="Only the rows and columns that show" on={visibleOnly} onTurn={setVisible} /></div>
  </Question>
}
function SizeDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [pick] = useState(() => currentPick(view.state.choice)), box = boxOfPick(pick), [of, setOf] = useState<LineKind>(pick.whole === 'rows' ? 'rows' : 'columns'), now = useRead(view.host, () => { const { rows, columns } = view.measured().metrics; return of === 'rows' ? rows.size(box.fromRow) : columns.size(box.fromColumn) }), [typed, setTyped] = useState<string>(), size = Number(typed ?? now), most = of === 'rows' ? 409 : 1_800
  const go = (to: number | 'fit'): void => { close(view); edit([setSize(of, addressOfBox(view, box, of), to)], of === 'rows' ? 'Row height' : 'Column width') }
  return <Question title="Size" onLeave={() => { close(view) }} buttons={<>{cancel(view)}<Press says="Fit to what is inside" look="plain" onPress={() => { go('fit') }} /><Press says="Set" look="main" off={!(size >= 0 && size <= most) || typed === ''} onPress={() => { go(size) }} /></>}>
    <div className="ao-pair"><Chosen says="Change" value={of} options={[{ value: 'columns', says: 'Column width' }, { value: 'rows', says: 'Row height' }]} onChoose={(to) => { setOf(to); setTyped(undefined) }} /><Entry says="Points" kind="number" value={typed ?? String(Math.round(now * 100) / 100)} onChange={setTyped} /></div>
  </Question>
}
function Dialog({ view, name }: Open & { readonly name: DialogName }): ReactNode {
  switch (name) {
    case 'sort': return <SortDialog view={view} />
    case 'functions': return <FunctionsDialog view={view} />
    case 'pasteSpecial': return <PasteDialog view={view} />
    case 'size': return <SizeDialog view={view} />
    case 'goalSeek': return <GoalDialog view={view} />
    case 'link': return <LinkDialog view={view} />
    case 'chart': return <ChartDialog view={view} />
    case 'fixedArray': return <FixedArrayDialog view={view} />
    case 'sensitivity': return <SensitivityDialog view={view} />
    case 'calculation': return <CalculationDialog view={view} />
    case 'protect': return <ProtectDialog view={view} />
    case 'fileLink': return <FileLinkDialog view={view} />
    case 'outside': return <OutsideDialog view={view} />
    case 'source': return <SourceDialog view={view} />
  }
}
export function Dialogs({ view }: Open): ReactNode {
  const name = usePart(view.followers, 'state', () => view.dialog)
  return name === undefined ? null : <Dialog key={name} view={view} name={name} />
}
