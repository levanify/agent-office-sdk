import { expect, it } from 'vitest'
import { commands, type Command } from './commands.ts'
import { matches, shownKeys } from './slide-keys.ts'

const press = (key: string, code: string, ...held: readonly ('shift' | 'alt' | 'ctrl' | 'meta')[]) => ({ key, code, shiftKey: held.includes('shift'), altKey: held.includes('alt'), ctrlKey: held.includes('ctrl'), metaKey: held.includes('meta') })
it('D12 no two commands take the same keys', () => {
  const keys = Object.values<Command>(commands).flatMap((c) => c.keys ?? [])
  expect(keys.filter((k, i) => keys.indexOf(k) !== i)).toEqual([])
})
it('D12 takes the main key of the computer, and knows signs by their key whatever Shift writes', () => {
  expect([matches('Mod+D', press('d', 'KeyD', 'meta'), true), matches('Mod+D', press('d', 'KeyD', 'ctrl'), true), matches('Mod+D', press('d', 'KeyD', 'ctrl'), false)]).toEqual([true, false, true])
  expect([matches('Mod+Shift+]', press('}', 'BracketRight', 'meta', 'shift'), true), matches('Mod+]', press('}', 'BracketRight', 'meta', 'shift'), true), matches('Mod+Alt+M', press('\u00b5', 'KeyM', 'meta', 'alt'), true)]).toEqual([true, false, true])
  expect([shownKeys('front', true), shownKeys('front', false)]).toEqual(['\u2318\u21e7]', 'Ctrl+Shift+]'])
})
