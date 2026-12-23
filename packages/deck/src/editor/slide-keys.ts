import type { KeyboardEvent } from 'react'
import { isApple, nextMark, typesText } from '@office/draw/editor'
import { spotOfCell } from './chosen-cells.ts'
import { command, commands, run, runCommand, type Command, type CommandName } from './commands.ts'
import { shapesRead } from '../model/reading-order.ts'
import type { DeckView } from './deck-view.ts'
import { setPosition } from './raw-edits.ts'
import { dragOf, questionShown } from './states/deck-editor.ts'

type Keys = Pick<KeyboardEvent, 'key' | 'code' | 'altKey' | 'shiftKey' | 'ctrlKey' | 'metaKey'>
const codes: Readonly<Record<string, string>> = {
  Equal: '=',
  Minus: '-',
  Period: '.',
  Comma: ',',
  BracketLeft: '[',
  BracketRight: ']',
  NumpadAdd: '=',
  NumpadSubtract: '-',
  NumpadEnter: 'Enter',
}
export function keyName({ key, code, altKey, shiftKey }: Keys): string {
  const digit = /^Digit(\d)$/.exec(code)?.[1]
  if (digit !== undefined) return digit
  if (codes[code] !== undefined) return codes[code]
  if (/^[a-z]$/i.test(key)) return key.toUpperCase()
  return altKey || shiftKey ? (/^Key([A-Z])$/.exec(code)?.[1] ?? key) : key
}
export function matches(shortcut: string, event: Keys, apple: boolean): boolean {
  const parts = shortcut.split('+'),
    name = parts.at(-1),
    has = (part: string): boolean => parts.slice(0, -1).includes(part)
  if (keyName(event) !== name || has('Shift') !== event.shiftKey || has('Alt') !== event.altKey) return false
  return has('Mod')
    ? apple
      ? event.metaKey && !event.ctrlKey
      : event.ctrlKey && !event.metaKey
    : has('Ctrl') === event.ctrlKey && !event.metaKey
}
export function shownKeys(name: CommandName, apple: boolean): string | undefined {
  const keys = command(name).keys?.[0]
  if (keys === undefined) return undefined
  if (!apple) return keys.replace('Mod', 'Ctrl')
  const signs: Readonly<Record<string, string>> = {
    Mod: '\u2318',
    Ctrl: '\u2303',
    Shift: '\u21e7',
    Alt: '\u2325',
    Delete: '\u232b',
    Enter: '\u21a9',
  }
  return keys
    .split('+')
    .map((part) => signs[part] ?? part)
    .join('')
}
const steps: Readonly<Record<string, readonly [number, number]>> = {
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0],
}
const withClipboard: readonly CommandName[] = ['cut', 'copy', 'paste', 'pasteText']
const take = (event: KeyboardEvent, go: () => void): void => {
  event.preventDefault()
  event.stopPropagation()
  go()
}
function pressedCommand(event: KeyboardEvent): Command | undefined {
  const apple = isApple()
  return typesText(event, apple)
    ? undefined
    : Object.entries<Command>(commands).find(
        ([name, c]) =>
          !withClipboard.some((n) => n === name) && c.keys?.some((keys) => matches(keys, event, apple)) === true,
      )?.[1]
}
function nudge(view: DeckView, [x, y]: readonly [number, number], event: Keys): void {
  const far = event.shiftKey ? 10 : event.altKey ? 0.25 : 1
  if (view.canEdit && view.chosen.every((s) => !s.still))
    view.edit([setPosition(view.addresses, { moveX: x * far, moveY: y * far })], 'Move')
}
function turnShapes(view: DeckView, by: 1 | -1): void {
  const spots = new Map(view.page?.spots.filter((s) => s.groups.length === 0).map((s) => [s.id, s])),
    all = shapesRead(view.entry === undefined ? undefined : view.deck.tree(view.entry.path)).flatMap(
      ({ id }) => spots.get(id) ?? [],
    ),
    now = all.findIndex((s) => s.id === view.choice.shapes[0]),
    next = all[(now < 0 ? (by > 0 ? 0 : all.length - 1) : now + by + all.length) % Math.max(1, all.length)]
  if (next !== undefined) {
    view.choose([next.id])
    view.revealChosen()
  }
}
function moveCell(view: DeckView, [x, y]: readonly [number, number], keep: boolean): boolean {
  const {
      cells,
      shapes: [table],
    } = view.choice,
    all = view.chosen[0]?.drawn?.cells
  if (cells === undefined || table === undefined || all === undefined) return false
  const now = all.find((c) => c.place.endsWith(`/${cells.to.row}/${cells.to.column}`))
  if (now === undefined) return false
  const row = y > 0 ? now.row + now.rows : now.row + y,
    column = x > 0 ? now.column + now.columns : now.column + x,
    next = all.find((c) => row >= c.row && row < c.row + c.rows && column >= c.column && column < c.column + c.columns)
  if (next !== undefined) {
    const to = spotOfCell(next)
    view.send({ kind: 'choose', with: { kind: 'cells', table, cells: { from: keep ? cells.from : to, to } } })
    view.reveal(next.frame)
  }
  return true
}
export function beginWriting(view: DeckView, all: boolean): boolean {
  const [spot] = view.chosen,
    { cells } = view.choice
  if (view.chosen.length !== 1 || spot === undefined || !view.canEdit) return false
  const first = spot.drawn?.cells?.[0],
    cell = spot.kind === 'table' ? (cells?.from ?? (first === undefined ? undefined : spotOfCell(first))) : undefined
  if (spot.kind === 'table' ? cell === undefined : !spot.writes) return false
  const writing = view.write(spot.id, cell)
  if (writing === undefined) return false
  if (all) writing.writer.chooseAll()
  else writing.atEnd()
  return true
}
function leave(view: DeckView): void {
  const { state, choice } = view,
    { doing } = state
  if (dragOf(state) !== undefined) {
    view.send({ kind: 'drop' })
    return
  }
  if (doing.kind !== 'looking') {
    view.send({ kind: 'stop' })
    view.takeKeys()
    return
  }
  if (view.copied !== undefined) {
    view.keepCopied(undefined)
    return
  }
  const [table] = choice.shapes,
    spot = view.chosen[0]
  if (choice.cells !== undefined && table !== undefined) view.choose([table])
  else view.choose(spot?.groups.at(-1) === undefined ? [] : [spot.groups.at(-1) ?? ''])
}
export function pressedWriting(view: DeckView, event: KeyboardEvent): boolean {
  if (event.nativeEvent.isComposing) return false
  if (event.key === 'Escape') {
    event.stopPropagation()
    event.preventDefault()
    const keep = view.choice
    view.send({ kind: 'stop' })
    if (keep.cells === undefined) view.choose(keep.shapes)
    view.takeKeys()
    return true
  }
  const pressed = pressedCommand(event)
  if (
    pressed === undefined ||
    pressed === commands.delete ||
    pressed === commands.selectAll ||
    pressed === commands.undo ||
    pressed === commands.redo
  )
    return false
  take(event, () => {
    runCommand(view, pressed)
  })
  return true
}
export function pressed(view: DeckView, event: KeyboardEvent): void {
  if (event.nativeEvent.isComposing || questionShown(view.state) !== undefined) return
  if (event.key === 'Escape') {
    take(event, () => {
      leave(view)
    })
    return
  }
  if (dragOf(view.state) !== undefined) return
  if (event.altKey && !event.metaKey && !event.ctrlKey && !event.shiftKey && view.choice.shapes.length === 1) {
    const { shapes } = view.choice,
      spot = view.page?.spots.find((s) => s.id === shapes[0])
    const mark = nextMark(spot?.drawn?.targets ?? [], view.choice.mark, event.key)
    if (mark !== undefined) {
      take(event, () => {
        view.send({ kind: 'choose', with: { kind: 'shapes', shapes, mark } })
        if (view.panel !== 'chart') view.openPanel('chart')
      })
      return
    }
  }
  const found = pressedCommand(event)
  if (found !== undefined) {
    take(event, () => {
      runCommand(view, found)
    })
    return
  }
  const mod = event.ctrlKey || event.metaKey,
    step = steps[event.key]
  if (step !== undefined && !mod) {
    take(event, () => {
      if (moveCell(view, step, event.shiftKey)) return
      if (view.choice.shapes.length > 0) nudge(view, step, event)
      else view.turnSlide(step[0] + step[1])
    })
    return
  }
  switch (event.key) {
    case 'Backspace':
    case 'Delete':
      take(event, () => {
        run(view, 'delete')
      })
      return
    case 'Tab':
      if (view.choice.cells !== undefined)
        take(event, () => {
          moveCell(view, [event.shiftKey ? -1 : 1, 0], false)
        })
      else if (view.choice.shapes.length > 0 || !event.shiftKey)
        take(event, () => {
          turnShapes(view, event.shiftKey ? -1 : 1)
        })
      return
    case 'PageDown':
      take(event, () => {
        view.turnSlide(1)
      })
      return
    case 'PageUp':
      take(event, () => {
        view.turnSlide(-1)
      })
      return
    case 'Home':
      take(event, () => {
        view.turnSlide(-view.deck.slides.length)
      })
      return
    case 'End':
      take(event, () => {
        view.turnSlide(view.deck.slides.length)
      })
      return
    case 'Enter':
      take(event, () => {
        if (view.state.doing.kind === 'cropping') view.send({ kind: 'stop' })
        else beginWriting(view, true)
      })
      return
    case 'F2':
      take(event, () => {
        beginWriting(view, false)
      })
      return
    default:
      if (
        !mod &&
        (event.key.length === 1 || event.key === 'Dead' || event.key === 'Process') &&
        (view.choice.cells !== undefined || view.chosen[0]?.kind !== 'table')
      )
        beginWriting(view, true)
  }
}
const everywhere: readonly CommandName[] = ['find', 'undo', 'redo']
export function pressedInPanel(view: DeckView, event: KeyboardEvent<HTMLElement>): void {
  const { target } = event
  if (
    event.nativeEvent.isComposing ||
    event.defaultPrevented ||
    !(target instanceof HTMLElement) ||
    target.closest('[popover]') !== null
  )
    return
  if (event.key === 'Escape') {
    event.preventDefault()
    view.takeKeys()
    return
  }
  const name = everywhere.find((one) => command(one).keys?.some((keys) => matches(keys, event, isApple())) === true)
  if (
    name === undefined ||
    (name !== 'find' && (target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement))
  )
    return
  event.preventDefault()
  run(view, name)
}
