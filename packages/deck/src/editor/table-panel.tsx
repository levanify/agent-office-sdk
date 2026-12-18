import type { ReactNode } from 'react'
import { Colours, Press, usePart } from '@office/draw/editor'
import { officeTableStyles } from '../model/office-table-styles.data.ts'
import { addressOfCells } from './chosen-cells.ts'
import { useLength } from './lengths.ts'
import { Amount, Chosen, Part, Tick, type Open } from './panel-fields.tsx'
import { setTableCells, setTableLayout } from './raw-edits.ts'
import type { TableFlag } from './shape-facts.ts'
import { Keys } from './shape-panel.tsx'
import { inkFor, useTheme } from './theme-ink.ts'

const flags: readonly { readonly flag: TableFlag; readonly says: string }[] = [{ flag: 'headingRow', says: 'Heading row' }, { flag: 'totalRow', says: 'Total row' }, { flag: 'firstColumn', says: 'First column stands out' }, { flag: 'lastColumn', says: 'Last column stands out' }, { flag: 'bandedRows', says: 'Every second row shaded' }, { flag: 'bandedColumns', says: 'Every second column shaded' }]
const styles: readonly string[] = officeTableStyles.map(([name]) => name)
const thin = { colour: { theme: 'dark1' }, width: 1 } as const
export function TablePanel({ view }: Open): ReactNode {
  const table = usePart(view.followers, 'state', () => view.facts.shape?.table), { canEdit, shapes, cells } = usePart(view.followers, 'state', () => view.look), theme = useTheme(view), { sign, points } = useLength(), [only] = shapes, off = !canEdit
  const box = usePart(view.followers, 'state', () => view.facts.cells)
  if (table === undefined || only === undefined) return null
  const range = box === undefined ? 'all' : addressOfCells(box)
  const style = (to: Readonly<Record<string, unknown>>, says: string): void => { view.edit([setTableCells(view.addressOf(only.id), range, { style: to })], says) }, layout = (to: Readonly<Record<string, unknown>>, says: string): void => { view.edit([setTableLayout(view.addressOf(only.id), to)], says) }
  const lengths = (count: number, from: number, to: number, n: number): readonly (number | null)[] => Array.from({ length: count }, (_, i) => (i >= from && i <= to ? n * points : null)), names = table.style === '' || styles.includes(table.style) ? styles : [table.style, ...styles]
  return <>
    <Part title="Table">
      <Chosen says="Style" value={table.style} options={[...(table.style === '' ? [{ value: '', says: 'None' }] : []), ...names.map((name) => ({ value: name, says: name }))]} off={off} onChoose={(name) => { if (name !== '') layout({ style: name }, 'Table style') }} />
      <div>{flags.map(({ flag, says }) => <Tick key={flag} says={says} on={table[flag]} off={off} onTurn={(on) => { layout({ [flag]: on }, says) }} />)}</div>
    </Part>
    <Part title={cells === undefined ? 'All cells' : `Cells ${range}`}>
      <div className="ao-row"><span>Fill</span><Colours says="Cell colour" icon="fill" value={undefined} none="No fill" off={off} theme={theme.map((t) => t.colour)} onChoose={(colour) => { style({ fill: colour === null ? 'none' : inkFor(theme, colour) }, 'Cell colour') }} /></div>
      <div className="ao-sides" role="group" aria-label="Lines"><Press says="All lines" look="plain" off={off} onPress={() => { style({ borders: { all: thin } }, 'Lines') }} /><Press says="Line above" look="plain" off={off} onPress={() => { style({ borders: { top: thin } }, 'Line above') }} /><Press says="Line below" look="plain" off={off} onPress={() => { style({ borders: { bottom: thin } }, 'Line below') }} /><Press says="No lines" look="plain" off={off} onPress={() => { style({ borders: { all: 'none' } }, 'No lines') }} /></div>
      <div className="ao-sides" role="group" aria-label="Text stands at the"><Press says="Top" look="plain" off={off} onPress={() => { style({ anchor: 'top' }, 'Text at the top') }} /><Press says="Middle" look="plain" off={off} onPress={() => { style({ anchor: 'middle' }, 'Text in the middle') }} /><Press says="Bottom" look="plain" off={off} onPress={() => { style({ anchor: 'bottom' }, 'Text at the bottom') }} /></div>
      {box === undefined ? <p className="ao-quiet">Click into a cell to change rows and columns</p> : <>
        <div className="ao-pair"><Amount says="Column width" unit={sign} value={box.wide / points} least={0.05} off={off} onDone={(n) => { layout({ columnWidths: lengths(box.toColumn + 1, box.fromColumn, box.toColumn, n) }, 'Column width') }} /><Amount says="Row height" unit={sign} value={box.high / points} least={0.05} off={off} onDone={(n) => { layout({ rowHeights: lengths(box.toRow + 1, box.fromRow, box.toRow, n) }, 'Row height') }} /></div>
        <div className="ao-sides"><Keys view={view} names={['rowAbove', 'rowBelow', 'deleteRows', 'columnLeft', 'columnRight', 'deleteColumns', 'merge']} /></div>
      </>}
    </Part>
  </>
}
