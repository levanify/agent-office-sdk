const sureDigits = 15
export const wholeCount = (n: number): number => Math.trunc(Number.isInteger(n) ? n : Number(n.toPrecision(sureDigits)))
