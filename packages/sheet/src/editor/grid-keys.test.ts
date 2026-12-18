import { expect, it } from 'vitest'
import { matches } from './grid-keys.ts'

const press = (key: string, code: string, held: readonly ('shift' | 'alt' | 'ctrl' | 'meta')[] = []) => ({ key, code, shiftKey: held.includes('shift'), altKey: held.includes('alt'), ctrlKey: held.includes('ctrl'), metaKey: held.includes('meta') })
it('E12 takes the main key of the computer, and not both at once', () => {
  expect(matches('Mod+B', press('b', 'KeyB', ['ctrl']), false)).toBe(true)
  expect(matches('Mod+B', press('b', 'KeyB', ['meta']), false)).toBe(false)
  expect(matches('Mod+B', press('b', 'KeyB', ['meta']), true)).toBe(true)
  expect(matches('Mod+B', press('b', 'KeyB', ['ctrl', 'meta']), true)).toBe(false)
  expect(matches('Mod+B', press('b', 'KeyB', ['ctrl', 'shift']), false)).toBe(false)
})
it('E12 knows a digit and a sign by its key, whatever the keyboard writes with Shift or Alt', () => {
  expect(matches('Ctrl+Shift+5', press('%', 'Digit5', ['ctrl', 'shift']), false)).toBe(true)
  expect(matches('Mod+;', press('\u2026', 'Semicolon', ['ctrl']), false)).toBe(true)
  expect(matches('Alt+A', press('\u00e5', 'KeyA', ['alt']), true)).toBe(true)
  expect(matches('Mod+Z', press('z', 'KeyW', ['ctrl']), false)).toBe(true)
})
