import type { KeyboardEvent } from 'react'
import { isApple, typesText } from '@office/draw/editor'
import { deletePicture } from './command-edits.ts'
import { command, commands, run, runCommand, type Command, type CommandName } from './commands.ts'
import type { DocView } from './doc-view.ts'
import { pictureSpot } from './pictures-on-page.ts'
import { questionShown } from './states/document-editor.ts'

type Keys = Pick<KeyboardEvent, 'key' | 'code' | 'altKey' | 'shiftKey' | 'ctrlKey' | 'metaKey'>
const codes: ReadonlyMap<string, string> = new Map([['Equal', '='], ['Minus', '-'], ['Period', '.'], ['Comma', ','], ['BracketLeft', '['], ['BracketRight', ']'], ['Backslash', '\\'], ['NumpadAdd', '='], ['NumpadSubtract', '-'], ['NumpadEnter', 'Enter']])
export function keyName({ key, code, altKey, shiftKey }: Keys): string {
  const digit = /^Digit(\d)$/.exec(code)?.[1]
  if (digit !== undefined) return digit
  const known = codes.get(code)
  if (known !== undefined) return known
  if (/^[a-z]$/i.test(key)) return key.toUpperCase()
  return altKey || shiftKey ? /^Key([A-Z])$/.exec(code)?.[1] ?? key : key
}
export function matches(shortcut: string, event: Keys, apple: boolean): boolean {
  const parts = shortcut.split('+'), name = parts.at(-1), has = (part: string): boolean => parts.slice(0, -1).includes(part)
  if (keyName(event) !== name || has('Shift') !== event.shiftKey || has('Alt') !== event.altKey) return false
  return has('Mod') ? (apple ? event.metaKey && !event.ctrlKey : event.ctrlKey && !event.metaKey) : !event.ctrlKey && !event.metaKey
}
const signs: ReadonlyMap<string, string> = new Map([['Mod', '\u2318'], ['Shift', '\u21e7'], ['Alt', '\u2325'], ['Enter', '\u21a9'], ['ArrowUp', '\u2191'], ['ArrowDown', '\u2193']]), words: ReadonlyMap<string, string> = new Map([['Mod', 'Ctrl'], ['ArrowUp', 'Up'], ['ArrowDown', 'Down']])
export function shownKeys(name: CommandName, apple: boolean): string | undefined {
  const keys = command(name).keys?.[0]?.split('+')
  return apple ? keys?.map((part) => signs.get(part) ?? part).join('') : keys?.map((part) => words.get(part) ?? part).join('+')
}
const ofWriter: ReadonlySet<CommandName> = new Set<CommandName>(['cut', 'copy', 'paste', 'pasteText', 'selectAll', 'undo', 'redo'])
const isOfWriter = (name: string): boolean => [...ofWriter].some((n) => n === name)
const pressedCommand = (event: KeyboardEvent): Command | undefined => { const apple = isApple(); return typesText(event, apple) ? undefined : Object.entries<Command>(commands).find(([name, c]) => !isOfWriter(name) && c.keys?.some((keys) => matches(keys, event, apple)) === true)?.[1] }
function leavePicture(view: DocView, picture: string, by: number): void {
  const spot = pictureSpot(view.doc, picture)
  view.send({ kind: 'choosePicture', picture: undefined })
  if (spot !== undefined) view.writing.writer.choose({ block: spot.block, at: spot.at + by })
}
function onPicture(view: DocView, picture: string, event: KeyboardEvent): boolean {
  switch (event.key) {
    case 'Backspace': case 'Delete': if (view.canEdit) deletePicture(view, picture); return true
    case 'ArrowLeft': case 'ArrowUp': leavePicture(view, picture, 0); return true
    case 'ArrowRight': case 'ArrowDown': case 'Enter': leavePicture(view, picture, 1); return true
    default: return false
  }
}
export function pressed(view: DocView, event: KeyboardEvent): boolean {
  if (event.nativeEvent.isComposing) return false
  const { picture, drag } = view.state, done = (): boolean => { event.preventDefault(); event.stopPropagation(); return true }
  if (questionShown(view.state) !== undefined) return done()
  if (event.key === 'Escape') {
    if (drag !== undefined) view.send({ kind: 'drop' })
    else if (picture !== undefined) view.send({ kind: 'choosePicture', picture: undefined })
    else if (view.writing.flow?.where !== 'body') view.backToBody()
    else if (!view.writing.writer.nothingChosen) view.writing.writer.choose(view.writing.writer.state.head)
    else if (view.panel !== undefined) view.openPanel(undefined)
    return done()
  }
  const found = pressedCommand(event)
  if (found !== undefined) { runCommand(view, found); return done() }
  if (picture !== undefined && !event.metaKey && !event.ctrlKey && onPicture(view, picture, event)) return done()
  if (picture !== undefined && (event.metaKey || event.ctrlKey) && /^(?:Arrow|Home$|End$|Page)/.test(event.key)) leavePicture(view, picture, 0)
  if (picture !== undefined && event.key.length === 1 && !event.metaKey && (!event.ctrlKey || typesText(event, isApple()))) leavePicture(view, picture, 1)
  if (event.key === 'F3') { view.openPanel(view.panel === 'find' ? undefined : 'find'); return done() }
  return false
}
const everywhere: readonly CommandName[] = ['find', 'undo', 'redo']
export function pressedInPanel(view: DocView, event: KeyboardEvent<HTMLElement>): void {
  const { target } = event
  if (event.nativeEvent.isComposing || event.defaultPrevented || !(target instanceof HTMLElement) || target.closest('[popover]') !== null) return
  if (event.key === 'Escape') { event.preventDefault(); view.takeKeys(); return }
  const name = everywhere.find((one) => command(one).keys?.some((keys) => matches(keys, event, isApple())) === true)
  if (name === undefined || name !== 'find' && (target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement)) return
  event.preventDefault()
  run(view, name)
}
