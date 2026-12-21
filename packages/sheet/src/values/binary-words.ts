import { failures } from './value.ts'

const limit = 281_474_976_710_656
const isWord = (number: number): boolean => Number.isInteger(number) && number >= 0 && number < limit

export function combineWords(left: number, right: number, combine: (a: bigint, b: bigint) => bigint) {
  if (!isWord(left) || !isWord(right)) return failures.number
  return Number(combine(BigInt(left), BigInt(right)))
}

export function shiftWord(number: number, places: number) {
  if (!isWord(number)) return failures.number
  if (number === 0) return 0
  const bits = Math.trunc(places)
  if (Math.abs(bits) > 53) return failures.number
  if (Math.abs(bits) > 48) return 0
  const result = Number(BigInt(number) << BigInt(bits))
  return result >= limit ? failures.number : result
}
