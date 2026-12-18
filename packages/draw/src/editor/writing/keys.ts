import type { Going } from './going.ts'

export interface KeyPress { readonly key: string; readonly shiftKey: boolean; readonly ctrlKey: boolean; readonly metaKey: boolean; readonly altKey: boolean }
export type Erasing = 'letterBefore' | 'letterAfter' | 'wordBefore' | 'wordAfter' | 'lineBefore' | 'lineAfter'
export type KeyMeaning = { readonly kind: 'go'; readonly to: Going; readonly more: boolean } | { readonly kind: 'erase'; readonly what: Erasing } | { readonly kind: 'all' } | { readonly kind: 'enter'; readonly line: boolean } | { readonly kind: 'tab'; readonly back: boolean } | { readonly kind: 'undo' } | { readonly kind: 'redo' }

const emacs: Readonly<Record<string, Going>> = { a: 'paragraphStart', e: 'paragraphEnd', b: 'left', f: 'right', p: 'up', n: 'down' }
const onApple: Readonly<Record<string, readonly [plain: Going, word: Going, far: Going]>> = {
  ArrowLeft: ['left', 'wordLeft', 'lineStart'], ArrowRight: ['right', 'wordRight', 'lineEnd'], ArrowUp: ['up', 'paragraphUp', 'start'], ArrowDown: ['down', 'paragraphDown', 'end'], Home: ['lineStart', 'lineStart', 'start'], End: ['lineEnd', 'lineEnd', 'end'], PageUp: ['screenUp', 'screenUp', 'screenUp'], PageDown: ['screenDown', 'screenDown', 'screenDown'],
}
const elsewhere: Readonly<Record<string, readonly [plain: Going, far: Going]>> = {
  ArrowLeft: ['left', 'wordLeft'], ArrowRight: ['right', 'wordRight'], ArrowUp: ['up', 'paragraphUp'], ArrowDown: ['down', 'paragraphDown'], Home: ['lineStart', 'start'], End: ['lineEnd', 'end'], PageUp: ['screenUp', 'screenUp'], PageDown: ['screenDown', 'screenDown'],
}
function erasing({ key, altKey, metaKey, ctrlKey }: KeyPress, apple: boolean): Erasing | undefined {
  const name = key === 'Backspace' || (apple && ctrlKey && key === 'h') ? 'Before' : key === 'Delete' || (apple && ctrlKey && key === 'd') ? 'After' : undefined
  if (apple && ctrlKey && key === 'k') return 'lineAfter'
  if (name === undefined) return undefined
  return (apple ? metaKey : false) ? `line${name}` : (apple ? altKey : ctrlKey) ? `word${name}` : `letter${name}`
}
export function meaningOf(press: KeyPress, apple: boolean): KeyMeaning | undefined {
  const { key, shiftKey: more, ctrlKey, metaKey, altKey } = press, mod = apple ? metaKey : ctrlKey, letter = key.toLowerCase(), erase = erasing(press, apple)
  if (erase !== undefined) return { kind: 'erase', what: erase }
  if (apple && ctrlKey && !metaKey && !altKey && emacs[letter] !== undefined) return { kind: 'go', to: emacs[letter], more }
  const way = apple ? onApple[key]?.[metaKey ? 2 : altKey ? 1 : 0] : elsewhere[key]?.[ctrlKey ? 1 : 0]
  if (way !== undefined) return (apple ? ctrlKey : altKey || metaKey) ? undefined : { kind: 'go', to: way, more }
  if (key === 'Enter') return mod || altKey ? undefined : { kind: 'enter', line: more }
  if (key === 'Tab') return mod || altKey || ctrlKey ? undefined : { kind: 'tab', back: more }
  if (!mod || altKey) return undefined
  if (letter === 'a' && !more) return { kind: 'all' }
  if (letter === 'z') return { kind: more ? 'redo' : 'undo' }
  return letter === 'y' && !apple ? { kind: 'redo' } : undefined
}
