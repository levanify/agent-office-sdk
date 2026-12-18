import type { ReactNode } from 'react'
import { Entry, IconPress } from '@office/draw/editor'
import { writeBox } from '../model/address.ts'
import type { Open } from './panel-fields.tsx'
import { boxOfPick, currentPick } from './states/choosing.ts'

export const chosenCells = ({ state }: Open['view']): string => { const pick = currentPick(state.choice); return writeBox(boxOfPick(pick), pick.whole === 'sheet' ? 'rows' : pick.whole) }
export function CellsEntry({ view, says, value, onChange }: Open & { readonly says: string; readonly value: string; readonly onChange: (cells: string) => void }): ReactNode {
  return <div className="ao-cells-entry"><Entry says={says} value={value} onChange={onChange} /><IconPress says="Take the chosen cells" icon="sheet" onPress={() => { onChange(chosenCells(view)) }} /></div>
}
