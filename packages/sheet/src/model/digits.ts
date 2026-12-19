const mostDigits = 15
export const digits15 = (x: number): number => Number(x.toPrecision(mostDigits))
export const withoutNoise = <Value>(value: Value): Value | number => (typeof value === 'number' ? digits15(value) : value)
export function typedDigits(text: string): string {
  const [, digits = '', power = ''] = /^([^e]*)(.*)$/i.exec(text) ?? []
  let counted = 0
  const cut = digits.replace(/\d/g, (digit) => (counted === 0 && digit === '0' ? digit : ++counted > mostDigits ? '0' : digit))
  return (counted > mostDigits && cut.includes('.') ? cut.replace(/\.?(?<!0)0+$/, '') : cut) + power
}
export const typedNumber = (text: string): number => Number(typedDigits(text))
