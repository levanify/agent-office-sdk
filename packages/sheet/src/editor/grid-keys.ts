import type { KeyboardEvent } from 'react'
import { isApple, nextMark, typesText } from '@office/draw/editor'
import { quotedSheet, readSpot, writeBox } from '../model/address.ts'
import { turnCheckbox } from './checkbox-here.ts'
import { command, commands, run, runCommand, type Command, type CommandName } from './commands.ts'
import { turnFixed } from './formula-words.ts'
import { wholeMerges, type Ground } from './ground.ts'
import { edgeOfData, endOfSheet, firstShown, stepTo, type Direction } from './moves.ts'
import { boxOfPick, currentPick, type Spot } from './states/choosing.ts'
import { fieldOf, questionShown } from './states/sheet-editor.ts'
import { mayPoint, type Typing } from './states/typing.ts'
import type { SheetView } from './sheet-view.ts'

type Keys = KeyboardEvent<HTMLTextAreaElement>
const codes: Readonly<Record<string, string>> = { Semicolon: ';', Equal: '=', Minus: '-', Backquote: '`', Quote: '\'', NumpadAdd: '=', NumpadSubtract: '-', NumpadEnter: 'Enter' }
export function keyName({ key, code, altKey, shiftKey }: Pick<Keys, 'key' | 'code' | 'altKey' | 'shiftKey'>): string {
  const digit = /^Digit(\d)$/.exec(code)?.[1]
  if (digit !== undefined) return digit
  if (codes[code] !== undefined) return codes[code]
  if (/^[a-z]$/i.test(key)) return key.toUpperCase()
  return altKey || shiftKey ? /^Key([A-Z])$/.exec(code)?.[1] ?? key : key
}
export function matches(shortcut: string, event: Pick<Keys, 'key' | 'code' | 'altKey' | 'shiftKey' | 'ctrlKey' | 'metaKey'>, apple: boolean): boolean {
  const parts = shortcut.split('+'), name = parts.at(-1), has = (part: string): boolean => parts.slice(0, -1).includes(part)
  if (keyName(event) !== name || has('Shift') !== event.shiftKey || has('Alt') !== event.altKey) return false
  if (has('Mod')) return apple ? event.metaKey !== event.ctrlKey : event.ctrlKey && !event.metaKey
  return has('Ctrl') === event.ctrlKey && !event.metaKey
}
const withKeys = (event: Keys, apple: boolean): Command | undefined => typesText(event, apple) ? undefined : Object.values<Command>(commands).find((c) => c.keys?.some((keys) => matches(keys, event, apple)) === true)
export function shownKeys(name: CommandName, apple: boolean): string | undefined {
  const keys = command(name).keys?.[0]
  if (keys === undefined) return undefined
  if (!apple) return keys.replace('Mod', 'Ctrl')
  const signs: Readonly<Record<string, string>> = { Mod: '\u2318', Ctrl: '\u2303', Shift: '\u21e7', Alt: '\u2325' }, parts = keys.split('+')
  return parts.map((part) => signs[part] ?? (part === 'Delete' ? '\u232b' : part)).join('')
}
const arrows: Readonly<Record<string, Direction>> = { ArrowUp: 'up', ArrowDown: 'down', ArrowLeft: 'left', ArrowRight: 'right' }
const take = (event: Keys, go: () => void): void => { event.preventDefault(); event.stopPropagation(); go() }

export function pressed(view: SheetView, event: Keys): void {
  if (event.nativeEvent.isComposing || questionShown(view.state) !== undefined) return
  const field = fieldOf(view.state)
  if (field !== undefined) { fieldKeys(view, event, field); return }
  if (view.state.doing.kind === 'dragging') { if (event.key === 'Escape') take(event, () => { view.send({ kind: 'cancel' }) }); return }
  if (view.drawing !== undefined && drawingKeys(view, event)) return
  gridKeys(view, event)
}
const everywhere: readonly CommandName[] = ['find', 'undo', 'redo']
export function pressedInPanel(view: SheetView, event: KeyboardEvent<HTMLElement>): void {
  const { target } = event
  if (event.nativeEvent.isComposing || event.defaultPrevented || !(target instanceof HTMLElement) || target.closest('[popover]') !== null) return
  if (event.key === 'Escape') { event.preventDefault(); view.takeKeys(); return }
  const name = everywhere.find((one) => command(one).keys?.some((keys) => matches(keys, event, isApple())) === true)
  if (name === undefined || name !== 'find' && (target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement)) return
  event.preventDefault()
  run(view, name)
}
function drawingKeys(view: SheetView, event: Keys): boolean {
  if (event.key === 'Escape') { take(event, () => { view.chooseDrawing(undefined) }); return true }
  const way = arrows[event.key], mod = event.ctrlKey || event.metaKey, by = mod ? 1 : 8
  if (way !== undefined && event.altKey && !mod && !event.shiftKey) {
    const chosen = view.drawings.chosen
    if (chosen?.drawing.kind === 'chart') {
      const made = view.measured().metrics.objects.of(chosen.drawing, chosen.frame)
      const mark = nextMark(typeof made === 'string' ? [] : made.targets ?? [], view.chartMark, event.key)
      if (mark !== undefined) {
        take(event, () => {
          view.chooseDrawing(chosen.drawing.id, mark)
          if (view.panel !== 'drawing') view.openPanel('drawing')
        })
        return true
      }
    }
  }
  if (way !== undefined && !event.shiftKey && !event.altKey) { take(event, () => { if (view.canEdit) view.drawings.nudge(way === 'left' ? -by : way === 'right' ? by : 0, way === 'up' ? -by : way === 'down' ? by : 0) }); return true }
  if (event.key === 'Enter' && !mod) { take(event, () => { if (view.panel !== 'drawing') view.openPanel('drawing') }); return true }
  if (mod && !event.shiftKey && !event.altKey && event.key.toLowerCase() === 'd') { take(event, () => { if (view.canEdit) view.drawings.duplicate() }); return true }
  if (event.key !== 'Delete' && event.key !== 'Backspace') return false
  take(event, () => { if (view.canEdit) view.drawings.remove(); else view.say('You can look at this file, and not change it') })
  return true
}
function page(view: SheetView, from: Spot, way: 1 | -1, across: boolean): Spot {
  const { panes } = view
  if (panes === undefined) return from
  const { rows, columns } = panes.metrics, room = (across ? panes.width - panes.heads.x - panes.still.x : panes.height - panes.heads.y - panes.still.y) / panes.scale
  if (across) return { row: from.row, column: columns.shownFrom(Math.max(1, Math.min(columns.length, columns.at(Math.max(0, columns.start(from.column) + way * room))))) }
  return { row: rows.shownFrom(Math.max(1, Math.min(rows.length, rows.at(Math.max(0, rows.start(from.row) + way * Math.max(20, room - 20)))))), column: from.column }
}
function home(view: SheetView, jump: boolean, from: Spot): Spot {
  const { rows, columns } = view.panes?.still ?? { rows: 0, columns: 0 }, column = from.column > columns || jump ? columns + 1 : 1
  return { row: jump ? rows + 1 : from.row, column }
}
function target(view: SheetView, ground: Ground, event: Keys, from: Spot): Spot | undefined {
  const way = arrows[event.key], jump = event.ctrlKey || event.metaKey
  if (way !== undefined) return jump ? edgeOfData(ground, from, way) : stepTo(ground, from, way)
  switch (event.key) {
    case 'Home': return firstShown(ground, home(view, jump, from))
    case 'End': return jump ? endOfSheet(ground) : { row: from.row, column: lastFilled(ground, from.row) }
    case 'PageDown': return page(view, from, 1, event.altKey)
    case 'PageUp': return page(view, from, -1, event.altKey)
    default: return undefined
  }
}
function lastFilled(ground: Ground, row: number): number {
  for (let column = Math.max(1, ground.used.columns); column > 1; column--) if (ground.filled(row, column) && ground.shownColumn(column)) return column
  return 1
}
function gridKeys(view: SheetView, event: Keys): void {
  const { ground, state: { choice } } = view, pick = currentPick(choice), mod = event.ctrlKey || event.metaKey
  if (event.key === 'F10' && event.shiftKey) { take(event, () => { openCellMenu(view) }); return }
  if (event.key === 'ArrowDown' && event.altKey) { take(event, () => { openList(view) }); return }
  if (!mod && (event.key === 'Enter' || event.key === 'Tab')) { take(event, () => { view.turn(event.key === 'Enter' ? (event.shiftKey ? 'up' : 'down') : event.shiftKey ? 'left' : 'right') }); return }
  if (event.key === ' ' && !mod && !event.shiftKey && !event.altKey && turnCheckbox(view, choice.active)) { take(event, () => undefined); return }
  if (event.key === ' ' && (mod || event.shiftKey)) {
    take(event, () => { const box = boxOfPick(pick); if (mod && event.shiftKey) run(view, 'selectAll'); else view.send({ kind: 'choose', with: { kind: 'pick', at: mod ? { row: 1, column: box.fromColumn } : { row: box.fromRow, column: 1 }, to: mod ? { row: ground.rows, column: box.toColumn } : { row: box.toRow, column: ground.columns }, whole: mod ? 'columns' : 'rows' } }) })
    return
  }
  const upright = event.key === 'ArrowUp' || event.key === 'ArrowDown', farthest = upright ? { row: pick.to.row, column: pick.from.column } : event.key.startsWith('Arrow') ? { row: pick.from.row, column: pick.to.column } : pick.to
  const reached = event.altKey && arrows[event.key] !== undefined ? undefined : target(view, ground, event, event.shiftKey ? farthest : choice.active)
  const spot = reached === undefined || !event.shiftKey || !event.key.startsWith('Arrow') ? reached : upright ? { row: reached.row, column: pick.to.column } : { row: pick.to.row, column: reached.column }
  if (spot !== undefined && !(mod && event.key.startsWith('Page'))) {
    take(event, () => {
      view.forgetTab()
      if (!event.shiftKey) { view.choose({ from: spot, to: spot, whole: 'cells' }); return }
      const { whole } = pick, to = { row: whole === 'columns' || whole === 'sheet' ? pick.to.row : spot.row, column: whole === 'rows' || whole === 'sheet' ? pick.to.column : spot.column }
      view.send({ kind: 'choose', with: { kind: 'reach', to } })
      view.reveal(wholeMerges(ground, { fromRow: whole === 'columns' ? view.panes?.list[0]?.seen.fromRow ?? 1 : to.row, toRow: whole === 'columns' ? view.panes?.list[0]?.seen.fromRow ?? 1 : to.row, fromColumn: whole === 'rows' ? view.panes?.list[0]?.seen.fromColumn ?? 1 : to.column, toColumn: whole === 'rows' ? view.panes?.list[0]?.seen.fromColumn ?? 1 : to.column }))
    })
    return
  }
  if (event.key === 'Escape') { take(event, () => { view.keepCopied(undefined); view.say(undefined) }); return }
  const apple = isApple()
  if (event.key === 'Backspace' && !mod && !apple) { take(event, () => { view.typing.typeIn('', 'cell') }); return }
  if (event.key === 'Backspace' && mod) { take(event, view.revealActive); return }
  const found = withKeys(event, apple)
  if (found !== undefined) take(event, () => { runCommand(view, found) })
}
export function openList(view: SheetView): void {
  const { active } = view.state.choice, frame = view.frameOf(wholeMerges(view.ground, { fromRow: active.row, toRow: active.row, fromColumn: active.column, toColumn: active.column })), filter = view.measured().marks.filters.get(`${active.row}:${active.column}`)
  if (frame === undefined) return
  if (filter !== undefined) view.openMenu({ of: 'filter', id: `${active.row}:${active.column}`, ...view.underFrame(frame) })
  else if (view.listAt(active) !== undefined) view.openMenu({ of: 'list', id: '', ...view.underFrame(frame) })
}
export function openCellMenu(view: SheetView): void {
  const { active } = view.state.choice, { whole } = currentPick(view.state.choice), frame = view.frameOf(wholeMerges(view.ground, { fromRow: active.row, toRow: active.row, fromColumn: active.column, toColumn: active.column }))
  if (frame === undefined || fieldOf(view.state) !== undefined) return
  view.openMenu({ ...(view.drawing === undefined ? { of: whole === 'rows' || whole === 'columns' ? whole : 'cells', id: '' } as const : { of: 'drawing', id: view.drawing } as const), ...view.underFrame(frame) })
}
export function pointAt(view: SheetView, from: Spot, to: Spot, more = false, whole: 'cells' | 'rows' | 'columns' = 'cells'): void {
  const field = fieldOf(view.state)
  if (field === undefined) return
  const { ground, sheet } = view, box = wholeMerges(ground, boxOfPick({ from, to, whole })), merge = ground.mergeAt(from), one = merge !== undefined && box.fromRow === merge.fromRow && box.toRow === merge.toRow && box.fromColumn === merge.fromColumn && box.toColumn === merge.toColumn ? { ...box, toRow: box.fromRow, toColumn: box.fromColumn } : box
  view.send({ kind: 'point', from, more, reference: `${sheet.id === view.sheetOf(field.sheet).id ? '' : `${quotedSheet(sheet.name)}!`}${writeBox(one, whole)}` })
}
function pointWithKeys(view: SheetView, event: Keys, field: Typing): boolean {
  const { doing } = view.state
  if (doing.kind !== 'typing' || field.way !== 'quick' || !mayPoint(field)) return false
  const { pointed } = field, box = pointed === undefined ? undefined : readSpot(field.text.slice(pointed.start, pointed.end))?.box, from = doing.pointing ?? (view.sheet.id === view.sheetOf(field.sheet).id ? field.at : { row: 0, column: 1 })
  const far = box === undefined ? from : { row: from.row === box.fromRow ? box.toRow : box.fromRow, column: from.column === box.fromColumn ? box.toColumn : box.fromColumn }, spot = target(view, view.ground, event, event.shiftKey ? far : from)
  if (spot === undefined) return false
  take(event, () => { pointAt(view, event.shiftKey ? from : spot, spot); view.reveal({ fromRow: spot.row, toRow: spot.row, fromColumn: spot.column, toColumn: spot.column }) })
  return true
}
function fieldKeys(view: SheetView, event: Keys, field: Typing): void {
  const { key } = event, mod = event.ctrlKey || event.metaKey, list = view.typing.suggestions, apple = isApple()
  if (list !== undefined && !mod) {
    if (key === 'ArrowDown' || key === 'ArrowUp') { take(event, () => { view.typing.suggest(key === 'ArrowDown' ? 1 : -1) }); return }
    if (key === 'Tab') { take(event, () => { view.typing.accept() }); return }
    if (key === 'Escape') { take(event, () => { view.typing.suggest('close') }); return }
  }
  if (key === 'Enter' && (event.altKey || apple && event.ctrlKey && event.metaKey)) { take(event, () => { view.send({ kind: 'type', with: { kind: 'swap', start: field.from, end: field.to, text: '\n' } }) }); return }
  if (key === 'F6') { view.typing.finish(); return }
  if (key === 'Enter') { take(event, () => { if (mod) view.typing.finish(undefined, 'everywhere'); else view.typing.finish(event.shiftKey ? 'up' : 'down') }); return }
  if (key === 'Tab') { take(event, () => { view.typing.finish(event.shiftKey ? 'left' : 'right') }); return }
  if (key === 'Escape') { take(event, () => { view.send({ kind: 'cancel' }); view.revealActive() }); return }
  if (key === 'F2') { take(event, () => { view.send({ kind: 'type', with: { kind: 'turnWay' } }) }); return }
  if (key === 'F4' || apple && event.metaKey && key === 't') {
    const turned = turnFixed(field.text, field.from, field.to)
    take(event, () => { if (turned !== undefined) view.send({ kind: 'type', with: { kind: 'swap', ...turned } }) })
    return
  }
  if (pointWithKeys(view, event, field)) return
  const way = arrows[key]
  if (way !== undefined && field.way === 'quick' && !event.shiftKey && !mod && !event.altKey) { take(event, () => { view.typing.finish(way, 'leaving') }); return }
  if (key === 'PageDown' || key === 'PageUp') { event.preventDefault(); return }
  if (mod && ['b', 'i', 'u', 'd', 'r', 'f', '1', 'k', 'h'].includes(key.toLowerCase())) event.preventDefault()
}
