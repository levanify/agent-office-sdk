// An editor without one effect, and without memo. Each component follows only what it shows.
import type { KeyboardEvent, MouseEvent, ReactNode, WheelEvent } from 'react'
import { cellId, type OpenFile } from './file.ts'
import { useCell, useChosen, useDoing, useIsChosen, useMayReturn, useQuestion, useRow } from './hooks.ts'
import type { CellId } from './states.ts'
import { asQuestion, type View } from './view.ts'
interface Open { readonly view: View }
const list = (count: number) => Array.from({ length: count }, (_, i) => i)
const named = (view: View, id: CellId) => `${view.name}-${id}`

export function ReaderCell({ view, id }: { readonly view: View; readonly id: CellId }) { const text = useCell(view.file, id), chosen = useIsChosen(view.file, id); return <td role="gridcell" id={named(view, id)} aria-selected={chosen}>{text}</td> }
/** A line of the copy stays, and shows another row when the view has moved. */
export function ReaderRow({ view, line }: Open & { readonly line: number }) { const row = useRow(view, line); return <tr role="row" aria-rowindex={row + 1}>{list(view.file.columns).map((c) => <ReaderCell key={c} view={view} id={cellId(row, c)} />)}</tr> }
export function ReaderCopy({ view }: Open) { return <table role="presentation"><tbody role="presentation">{list(view.shown).map((line) => <ReaderRow key={line} view={view} line={line} />)}</tbody></table> }
export function FormulaBar({ file }: { readonly file: OpenFile }) { const doing = useDoing(file), shown = useCell(file, doing.at); return <output>{doing.kind === 'typing' ? doing.text : shown}</output> }
const reasons = { locked: 'someone else is typing there', deleted: 'that cell was deleted', refused: 'the server did not accept it' } as const
export function Question({ file }: { readonly file: OpenFile }) {
  const asked = useQuestion(file), mayReturn = useMayReturn(file); if (!asked) return null
  // A click beside the question would take the keyboard away from it.
  const stay = (event: MouseEvent) => { if (event.target === event.currentTarget) event.preventDefault() }
  const leave = () => { file.do({ kind: 'leave', id: asked.id }) }
  return <dialog key={asked.id} ref={asQuestion} tabIndex={-1} aria-label="Not saved" onMouseDown={stay} onClose={({ currentTarget }) => { if (!currentTarget.open) leave() }}><p>{`"${asked.text}" was not saved: ${reasons[asked.why]}`}</p><button onClick={leave}>Leave it out</button><button disabled={!mayReturn} onClick={() => { file.do({ kind: 'putIn', id: asked.id, at: asked.at }) }}>Type it again</button></dialog>
}
/** It follows the chosen cell, and what is inside it does not. */
export function Keys({ view, children }: Open & { readonly children: ReactNode }) {
  const { file } = view, at = useChosen(file)
  // Each key is used once. Otherwise the Escape that ends typing would go on to the browser, which closes a question that came up because of it, before anybody has read it.
  const press = (event: KeyboardEvent) => { const { key, metaKey, ctrlKey } = event; if (metaKey || ctrlKey) return; event.preventDefault(); if (key === 'Enter') file.do({ kind: 'enter' }); else if (key === 'Escape') file.do({ kind: 'escape' }); else if (key === 'Backspace') file.do({ kind: 'erase' }); else if (key.length === 1) file.do({ kind: 'key', letter: key }) }
  const turn = ({ deltaY }: WheelEvent) => { view.scroll(view.top() + deltaY / view.screen.rowHeight) }
  return <div role="grid" aria-label="Cells" aria-rowcount={file.rows} aria-colcount={file.columns} aria-activedescendant={named(view, at)} tabIndex={0} onKeyDown={press} onWheel={turn}>{children}</div>
}
export function Workspace({ view }: Open) {
  // We give the keyboard to the cells first. If the browser did it after this, it would take it away from a question that this click brings up.
  const choose = (event: MouseEvent) => { const { nativeEvent } = event; event.preventDefault(); view.takeKeys(); view.file.do({ kind: 'pick', at: view.cellAt(nativeEvent.offsetX, nativeEvent.offsetY) }) }
  return <main><FormulaBar file={view.file} /><Keys view={view}><canvas ref={view.attach} onMouseDown={choose} /><ReaderCopy view={view} /></Keys><Question file={view.file} /></main>
}
