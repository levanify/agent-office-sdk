const mostDigits = 15
export const digits15 = (x: number): number => Number(x.toPrecision(mostDigits))
export const withoutNoise = <Value>(value: Value): Value | number => (typeof value === 'number' ? digits15(value) : value)
export function typedNumber(text: string): number {
  const [, digits = '', power = ''] = /^([^e]*)(.*)$/i.exec(text) ?? []
  let counted = 0
  return Number(digits.replace(/\d/g, (digit) => (counted === 0 && digit === '0' ? digit : ++counted > mostDigits ? '0' : digit)) + power)
}
