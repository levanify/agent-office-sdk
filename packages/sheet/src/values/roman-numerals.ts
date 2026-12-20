import { failures } from './value.ts'

const letters = 'MDCLXVI'
const amounts = [1000, 500, 100, 50, 10, 5, 1] as const

export function romanText(number: number, form: number) {
  if (number < 0 || number > 3999 || form < 0 || form > 4) return failures.value
  let remaining = Math.trunc(number), text = ''
  for (const [index, value] of amounts.entries()) {
    const letter = letters.charAt(index)
    while (remaining >= value) {
      text += letter
      remaining -= value
    }
    const classic = index + (index % 2 === 0 ? 2 : 1)
    for (let before = Math.min(classic + Math.trunc(form), amounts.length - 1); before >= classic; before--) {
      const smaller = amounts[before]
      if (smaller === undefined || value - smaller > remaining) continue
      text += letters.charAt(before) + letter
      remaining -= value - smaller
      break
    }
  }
  return text
}

export function romanValue(text: string) {
  if (text.length > 255) return failures.value
  const input = text.trim().toUpperCase(), negative = input.startsWith('-')
  if (input === '-') return failures.value
  let total = 0, previous = 0
  for (const letter of negative ? input.slice(1) : input) {
    const value = amounts[letters.indexOf(letter)]
    if (value === undefined) return failures.value
    total += previous < value ? -previous : previous
    previous = value
  }
  return (negative ? -1 : 1) * (total + previous)
}
