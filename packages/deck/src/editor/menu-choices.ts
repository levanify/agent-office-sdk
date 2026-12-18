import { isApple, type MenuItem } from '@office/draw/editor'
import { command, isThere, mayRun, run, type CommandName } from './commands.ts'
import type { DeckView, MenuShown } from './deck-view.ts'
import type { Look } from './look.ts'
import { shownKeys } from './slide-keys.ts'

export function itemsOf(view: DeckView, look: Look, asked: readonly (CommandName | 'line')[]): readonly MenuItem[] {
  const apple = isApple(), names = asked.filter((name) => name === 'line' || isThere(view, name))
  return names.flatMap((name, i): readonly MenuItem[] => {
    if (name === 'line') return []
    const { says, icon, on } = command(name), keys = shownKeys(name, apple)
    return [{ says, onPress: () => { run(view, name) }, ...(on?.(look) === true ? { on: true } : {}), off: !mayRun(look, command(name)), lineAbove: i > 0 && names[i - 1] === 'line', ...(icon === undefined ? {} : { icon }), ...(keys === undefined ? {} : { keys }) }]
  })
}
const clips = ['cut', 'copy', 'paste', 'pasteText'] as const
export function itemsFor(view: DeckView, menu: MenuShown): readonly MenuItem[] {
  const { look } = view, [only] = look.shapes, reads = !look.canEdit
  if (reads) return itemsOf(view, look, ['copy', 'line', ...(look.canSay ? ['comment'] as const : []), 'present'])
  switch (menu.of) {
    case 'text': return itemsOf(view, look, [...clips, 'line', 'bold', 'italic', 'underline', 'line', 'webLink', 'fileLink', 'line', 'comment', 'format'])
    case 'cells': return itemsOf(view, look, [...clips, 'line', 'rowAbove', 'rowBelow', 'columnLeft', 'columnRight', 'line', 'deleteRows', 'deleteColumns', 'merge', 'line', 'chooseTable', 'comment', 'format'])
    case 'desk': return itemsOf(view, look, ['paste', 'pasteText', 'selectAll', 'line', 'newSlide', 'slide', 'line', 'comment', 'present'])
    case 'slide': return itemsOf(view, look, ['newSlide', 'copySlide', 'deleteSlide', 'line', 'hideSlide', 'section', 'slide', 'line', 'comment', 'present'])
    case 'shape': return itemsOf(view, look, [...clips, 'duplicate', 'delete', 'line', 'front', 'back', ...(look.shapes.length > 1 ? ['group'] as const : []), ...(only?.kind === 'group' ? ['ungroup'] as const : []), 'line', ...(only?.kind === 'picture' ? ['crop'] as const : []), 'webLink', 'source', 'comment', 'format'])
  }
}
