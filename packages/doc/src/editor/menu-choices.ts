import { isApple, type MenuItem } from '@office/draw/editor'
import { command, isThere, mayRun, run, type CommandName } from './commands.ts'
import { shownKeys } from './doc-keys.ts'
import type { DocView, MenuShown } from './doc-view.ts'
import type { Look } from './look.ts'

export function itemsOf(view: DocView, look: Look, asked: readonly (CommandName | 'line')[]): readonly MenuItem[] {
  const apple = isApple(), names = asked.filter((name) => name === 'line' || isThere(view, name) && (look.canEdit || mayRun(look, command(name)))), first = names.findIndex((name) => name !== 'line')
  return names.flatMap((name, i): readonly MenuItem[] => {
    if (name === 'line') return []
    const { says, icon, on } = command(name), keys = shownKeys(name, apple)
    return [{ says, onPress: () => { run(view, name) }, ...(on?.(look) === true ? { on: true } : {}), off: !mayRun(look, command(name)), lineAbove: i > first && names[i - 1] === 'line', ...(icon === undefined ? {} : { icon }), ...(keys === undefined ? {} : { keys }) }]
  })
}
const clips = ['cut', 'copy', 'paste', 'pasteText'] as const
export const cellNames = ['rowAbove', 'rowBelow', 'columnLeft', 'columnRight', 'line', 'deleteRows', 'deleteColumns', 'deleteTable', 'merge'] as const
export function itemsFor(view: DocView, { of }: MenuShown): readonly MenuItem[] {
  const { look } = view
  if (!look.canEdit) return itemsOf(view, look, ['copy', 'selectAll', 'line', 'comment', 'find'])
  if (of === 'picture') return itemsOf(view, look, ['pictureLook', ...(look.chart ? ['copyChart'] as const : []), 'caption', 'source', 'comment', 'line', 'delete'])
  return itemsOf(view, look, [...clips, 'line', ...(look.table === undefined ? [] : [...cellNames, 'line', 'tableLook', 'line'] as const), ...(look.paragraph.list === 'numbers' ? ['restart', 'continue', 'line'] as const : []), 'webLink', 'fileLink', 'source', 'line', 'comment', 'paragraph'])
}
