export interface SignKey { readonly key: string; readonly ctrlKey: boolean; readonly altKey: boolean; readonly getModifierState: (name: 'AltGraph') => boolean }
const oneSign = /^.$/su, ownSign = /^(?:[a-z0-9=-]|(?!\p{Script=Latin})\p{L})$/iu
export function typesText(press: SignKey, apple: boolean): boolean {
  const { key, ctrlKey, altKey } = press
  if (apple || key !== 'Dead' && !oneSign.test(key)) return false
  return press.getModifierState('AltGraph') || ctrlKey && altKey && !ownSign.test(key)
}
