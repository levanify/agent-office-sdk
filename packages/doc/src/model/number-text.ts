const roman: readonly (readonly [number, string])[] = [
  [1000, 'm'],
  [900, 'cm'],
  [500, 'd'],
  [400, 'cd'],
  [100, 'c'],
  [90, 'xc'],
  [50, 'l'],
  [40, 'xl'],
  [10, 'x'],
  [9, 'ix'],
  [5, 'v'],
  [4, 'iv'],
  [1, 'i'],
]
const ones = [
  'zero',
  'one',
  'two',
  'three',
  'four',
  'five',
  'six',
  'seven',
  'eight',
  'nine',
  'ten',
  'eleven',
  'twelve',
  'thirteen',
  'fourteen',
  'fifteen',
  'sixteen',
  'seventeen',
  'eighteen',
  'nineteen',
] as const
const tens = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'] as const
const ordinals: ReadonlyMap<string, string> = new Map([
  ['one', 'first'],
  ['two', 'second'],
  ['three', 'third'],
  ['five', 'fifth'],
  ['eight', 'eighth'],
  ['nine', 'ninth'],
  ['twelve', 'twelfth'],
])
const chinese = ['〇', '一', '二', '三', '四', '五', '六', '七', '八', '九'] as const

const longest = 5_000
function inRoman(n: number): string {
  let left = n,
    out = ''
  for (const [value, letters] of roman)
    while (left >= value) {
      out += letters
      left -= value
    }
  return out
}
const inLetters = (n: number): string => String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.ceil(n / 26))
function inWords(n: number): string {
  if (n < 20) return ones[n] ?? String(n)
  if (n < 100) return `${tens[Math.floor(n / 10)] ?? ''}${n % 10 === 0 ? '' : `-${inWords(n % 10)}`}`
  if (n < 1000) return `${inWords(Math.floor(n / 100))} hundred${n % 100 === 0 ? '' : ` ${inWords(n % 100)}`}`
  return n < 1_000_000
    ? `${inWords(Math.floor(n / 1000))} thousand${n % 1000 === 0 ? '' : ` ${inWords(n % 1000)}`}`
    : String(n)
}
function ordinalWords(n: number): string {
  const words = inWords(n),
    last = /(?<![a-z])[a-z]+$/.exec(words)?.[0] ?? '',
    start = words.slice(0, words.length - last.length)
  return start + (ordinals.get(last) ?? (last.endsWith('y') ? `${last.slice(0, -1)}ieth` : `${last}th`))
}
const capital = (text: string): string => text.slice(0, 1).toUpperCase() + text.slice(1)
const ending = (n: number): string =>
  n % 100 >= 11 && n % 100 <= 13 ? 'th' : (['th', 'st', 'nd', 'rd'][n % 10] ?? 'th')
function inChinese(n: number): string {
  if (n < 10) return chinese[n] ?? ''
  if (n < 20) return `十${n % 10 === 0 ? '' : (chinese[n % 10] ?? '')}`
  return n < 100
    ? `${chinese[Math.floor(n / 10)] ?? ''}十${n % 10 === 0 ? '' : (chinese[n % 10] ?? '')}`
    : String(n)
        .split('')
        .map((d) => chinese[Number(d)] ?? d)
        .join('')
}

export function numberText(n: number, format: string): string {
  if (n < 1 && format !== 'decimal' && format !== 'decimalZero') return String(n)
  switch (format) {
    case 'lowerRoman':
      return n > longest ? String(n) : inRoman(n)
    case 'upperRoman':
      return n > longest ? String(n) : inRoman(n).toUpperCase()
    case 'lowerLetter':
      return n > longest ? String(n) : inLetters(n)
    case 'upperLetter':
      return n > longest ? String(n) : inLetters(n).toUpperCase()
    case 'decimalZero':
      return n >= 0 && n < 10 ? `0${n}` : String(n)
    case 'ordinal':
      return `${n}${ending(n)}`
    case 'cardinalText':
      return capital(inWords(n))
    case 'ordinalText':
      return capital(ordinalWords(n))
    case 'numberInDash':
      return `- ${n} -`
    case 'decimalEnclosedParen':
      return `(${n})`
    case 'decimalEnclosedFullstop':
      return `${n}.`
    case 'decimalEnclosedCircle':
    case 'decimalEnclosedCircleChinese':
      return n <= 20 ? String.fromCharCode(0x2460 + n - 1) : String(n)
    case 'chineseCounting':
    case 'chineseCountingThousand':
    case 'ideographDigital':
    case 'japaneseCounting':
    case 'taiwaneseCounting':
    case 'taiwaneseCountingThousand':
      return inChinese(n)
    case 'bullet':
    case 'none':
      return ''
    default:
      return String(n)
  }
}
