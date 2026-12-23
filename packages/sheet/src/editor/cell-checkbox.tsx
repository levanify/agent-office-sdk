import type { CellReply } from '@office/core'
import { Tick, usePart, useRead } from '@office/draw/editor'
import type { ReactNode } from 'react'
import { checkboxText } from '../model/checkbox-state.ts'
import { cellReply } from '../read/cell-reply.ts'
import { setCells } from './raw-edits.ts'
import type { SheetView } from './sheet-view.ts'
import { oneCell } from './states/choosing.ts'

function says({ checked, unchecked, state }: NonNullable<CellReply['checkbox']>): string {
  if (state === 'checked') return checkboxText(checked)
  if (state === 'unchecked') return checkboxText(unchecked)
  return state === 'blank' ? 'Empty' : `Not ${checkboxText(checked)} or ${checkboxText(unchecked)}`
}
export function CellCheckbox({ view }: { readonly view: SheetView }): ReactNode {
  const look = usePart(view.followers, 'state', () => view.look)
  const active = look.choice.active
  const cell = useRead(view.host, ({ reader }) => cellReply(reader, { sheet: view.sheet, ...active }))
  const box = cell.checkbox
  if (box === undefined) return null
  const toggle = (): void => {
    const at = view.addressOf(oneCell(active).picks[0])
    const next = box.on ? box.unchecked : box.checked
    view.edit([setCells(at, [[typeof next === 'string' ? { kind: 'text', text: next } : next]])], 'Toggle checkbox')
  }
  return (
    <div className="ao-formula-tick">
      <Tick
        says={says(box)}
        on={box.on}
        off={!look.canEdit || (cell.state !== 'typed' && cell.state !== 'empty')}
        onTurn={toggle}
      />
    </div>
  )
}
