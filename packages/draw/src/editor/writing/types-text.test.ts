import { describe, expect, it } from 'vitest'
import { typesText, type SignKey } from './types-text.ts'

const key = (key: string, held: string): SignKey => ({ key, ctrlKey: held.includes('Ctrl'), altKey: held.includes('Alt') && !held.includes('AltGraph'), getModifierState: (name) => held === name })
describe('a key that writes a sign', () => {
  it('K46 knows the third sign of a key, as on German, Polish and French keyboards', () => {
    for (const press of [key('@', 'Ctrl+Alt'), key('\u00b2', 'Ctrl+Alt'), key('~', 'Ctrl+Alt'), key('\u0105', 'Ctrl+Alt'), key('@', 'AltGraph'), key('Dead', 'Ctrl+Alt')]) expect(typesText(press, false)).toBe(true)
  })
  it('K46 leaves the shortcuts alone', () => {
    for (const press of [key('2', 'Ctrl+Alt'), key('q', 'Ctrl+Alt'), key('b', 'Ctrl'), key('=', 'Ctrl+Alt'), key('\u0439', 'Ctrl+Alt'), key('ArrowUp', 'Ctrl+Alt')]) expect(typesText(press, false)).toBe(false)
    expect(typesText(key('\u2122', 'Alt'), true)).toBe(false)
  })
})
