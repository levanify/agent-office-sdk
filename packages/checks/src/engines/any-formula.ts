import { askedFunctions } from './any-formula.data.ts'

type Random = (most: number) => number
interface Asked {
  readonly name: string
  readonly least: number
  readonly most: number
  readonly inputs: string
}
const asked: readonly Asked[] = askedFunctions.split(',').map((line) => {
  const [name = '', least = '0', most = '0', inputs = '-'] = line.trim().split(' ')
  return { name, least: Number(least), most: Number(most), inputs: inputs === '-' ? '' : inputs }
})
const words = [
    'apple',
    'Apple',
    'two words',
    'x*y',
    'a?b',
    '~',
    '',
    ' 12',
    '50%',
    '2024-01-31',
    'TRUE',
    'été',
    'a,b;c',
    '-',
  ],
  numbers = [0, 1, -1, 2.5, 0.5, 1.005, 2.675, 1e-9, 1e15, 123456789.123, -3.7, 100, 45_000],
  failures = ['#N/A', '#DIV/0!', '#VALUE!'],
  criteria = [
    '"<>0"',
    '"<>"',
    '""',
    '">1"',
    '"<5"',
    '"=0"',
    '3',
    '"<>x"',
    '"a*"',
    '"?????"',
    '"~*"',
    '"="',
    'TRUE',
    '"#N/A"',
  ],
  formats = ['0', '0.00', '#,##0.00;(#,##0)', '0.0%', 'd mmm yyyy', '0.0E+00', '[>9]0;General', '@', '# ?/?', ';;;'],
  operators = ['+', '-', '*', '/', '^', '&', '=', '<>', '<', '>', '<=', '>='],
  lambdas: Readonly<Record<string, readonly string[]>> = {
    L: ['LAMBDA(x,x*2)', 'LAMBDA(x,IF(x>2,x,"no"))', 'LAMBDA(x,LEN(x))'],
    K: ['LAMBDA(a,b,a+b)', 'LAMBDA(a,b,a&b)', 'LAMBDA(a,b,IF(ISNUMBER(b),MAX(a,b),a))'],
    A: ['LAMBDA(x,SUM(x))', 'LAMBDA(x,COUNTA(x))', 'LAMBDA(x,INDEX(x,1))'],
    G: ['SUM', 'MAX', 'COUNTA', 'LAMBDA(x,ROWS(x))'],
  },
  rows = 16,
  columns = 'ABCDEF',
  deepest = 3

const one = <T>(random: Random, all: readonly T[], otherwise: T): T => all[random(all.length)] ?? otherwise
export function anyValue(random: Random): string | number | boolean {
  switch (random(4)) {
    case 0:
      return `${one(random, words, 'apple')}`
    case 1:
      return random(2) === 0
    case 2:
      return `=${one(random, failures, '#N/A')}`
    default:
      return one(random, numbers, 1)
  }
}
class Writer {
  readonly #random: Random
  #top = 1
  #height = 1
  constructor(random: Random) {
    this.#random = random
  }
  #pick(all: readonly string[]): string {
    return one(this.#random, all, '1')
  }
  #cell(): string {
    return `${this.#pick(columns.split(''))}${1 + this.#random(rows + 2)}`
  }
  #range(): string {
    return `${this.#cell()}:${this.#cell()}`
  }
  #beside(wide = 1): string {
    const from = this.#random(columns.length)
    return `${columns[from] ?? 'A'}${this.#top}:${'ABCDEFGH'[from + wide - 1] ?? 'H'}${this.#top + this.#height - 1}`
  }
  #said(): string {
    return `"${this.#pick(words)}"`
  }
  #number(): string {
    return this.#pick([this.#cell(), this.#cell(), String(this.#random(12) - 3), String(one(this.#random, numbers, 1))])
  }
  #input(kind: string): string {
    const known = lambdas[kind]
    if (known !== undefined) return this.#pick(known)
    switch (kind) {
      case 'n':
        return this.#number()
      case 'i':
      case 'I':
        return this.#pick(['1', '2', '3', '5', '2.9', this.#cell()])
      case 'j':
        return this.#pick(['-3', '-1', '0', '1', '2', '1.7', this.#cell()])
      case 'b':
        return this.#pick(['TRUE', 'FALSE', '0', '1', `${this.#cell()}>2`])
      case 'B':
        return `${this.#beside()}>${this.#random(4)}`
      case 't':
        return this.#pick([this.#said(), this.#cell(), '"a"', '" "', '","'])
      case 'y':
        return this.#pick(['2024', '1900', '99', '0', '9999'])
      case 'd':
      case 'D':
        return this.#pick(['45000', '45351', 'DATE(2024,2,29)', '"2024-01-31"', '60', '0', this.#cell()])
      case 'u':
        return this.#pick(['"y"', '"m"', '"d"', '"md"', '"ym"', '"yd"', '"x"'])
      case 'H':
      case 'C':
      case 'R':
        return this.#pick([this.#range(), this.#range(), '{1,"a";TRUE,#N/A}', this.#cell()])
      case 'r':
        return this.#pick([this.#range(), this.#range(), '{1,2,3;4,5,6}', this.#number()])
      case 'm':
      case 'M':
      case 'X':
        return this.#beside()
      case 'T':
        return this.#beside(3)
      case 'c':
        return this.#pick([...criteria, `">"&${this.#cell()}`, this.#cell()])
      case 'f':
        return `"${this.#pick(formats)}"`
      case 'p':
        return this.#pick(['0.05', '0.1/12', '0', '-0.02', '1.5', this.#cell()])
      case 'q':
        return this.#pick(['0', '1', '0.5', '0.25', '1.1'])
      default:
        return this.#pick([this.#number(), this.#cell(), this.#said(), 'TRUE'])
    }
  }
  #call({ name, least, most, inputs }: Asked, depth: number): string {
    this.#top = 1 + this.#random(4)
    this.#height = one(this.#random, [1, 3, 5, 9, 18], 3)
    const repeats = inputs.endsWith('*'),
      kinds = repeats ? inputs.slice(0, -1) : inputs,
      longest = Math.min(most, repeats ? kinds.length + 3 : kinds.length),
      wanted = least + this.#random(Math.max(1, longest - least + 1)),
      isEven = /^(?:IFS|COUNTIFS)$/.test(name),
      isOdd = /^(?:SUM|AVERAGE|MAX|MIN)IFS$/.test(name) || (name === 'SORTBY' && wanted > 2),
      count = (isEven && wanted % 2 === 1) || (isOdd && wanted % 2 === 0) ? wanted - 1 : wanted
    return `${name}(${Array.from({ length: count }, (_, i) => this.#given(kinds[Math.min(i, kinds.length - 1)] ?? 'n', i >= least, depth)).join(',')})`
  }
  #given(kind: string, mayLeaveOut: boolean, depth: number): string {
    if (mayLeaveOut && this.#random(9) === 0) return ''
    if (lambdas[kind] === undefined) {
      if (this.#random(9) === 0) return this.#input(this.#pick('nivtrRdbcT'.split('')))
      if (depth < deepest && this.#random(8) === 0) return this.anything(depth + 1)
    }
    return this.#input(kind)
  }
  anything(depth = 0): string {
    const inside = (): string =>
      this.#random(3) === 0 ? this.#input('r') : depth < deepest ? this.#given('v', false, depth) : this.#number()
    if (this.#random(6) === 0) return `(${inside()}${this.#pick(operators)}${inside()})`
    const f = asked[this.#random(asked.length)]
    return f === undefined ? this.#number() : this.#call(f, depth)
  }
}
export const anyFormula = (random: Random): string => new Writer(random).anything()
