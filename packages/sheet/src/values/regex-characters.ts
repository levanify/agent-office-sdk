import { BadPattern, type CharacterTest } from './regex-parts.ts'

const between =
  (from: number, to: number): CharacterTest =>
  (c) =>
    c >= from && c <= to
export const anyOf =
  (tests: readonly CharacterTest[]): CharacterTest =>
  (c) =>
    tests.some((test) => test(c))
export const not =
  (test: CharacterTest): CharacterTest =>
  (c) =>
    !test(c)
const digit = between(48, 57),
  lower = between(97, 122),
  upper = between(65, 90),
  letter = anyOf([lower, upper]),
  blank: CharacterTest = (c) => c === 32 || c === 9,
  space = anyOf([between(9, 13), (c) => c === 32]),
  inLine = not((c) => c === 10)
export const isWordPart: CharacterTest = anyOf([letter, digit, (c) => c === 95])
export const isLineBreak: CharacterTest = (c) => c === 10
export const anything: CharacterTest = () => true
export const notLineBreak = inLine

const named: Readonly<Record<string, CharacterTest>> = {
  alpha: letter,
  digit,
  alnum: anyOf([letter, digit]),
  upper,
  lower,
  space,
  blank,
  punct: anyOf([between(33, 47), between(58, 64), between(91, 96), between(123, 126)]),
  word: isWordPart,
  xdigit: anyOf([digit, between(97, 102), between(65, 70)]),
  cntrl: anyOf([between(0, 31), (c) => c === 127]),
  print: between(32, 126),
  graph: between(33, 126),
  ascii: between(0, 127),
}
export function namedCharacters(name: string): CharacterTest {
  const wanted = name.startsWith('^') ? name.slice(1) : name,
    test = Object.hasOwn(named, wanted) ? named[wanted] : undefined
  if (test === undefined) throw new BadPattern(`There is no kind of character named ${wanted}`)
  return name.startsWith('^') ? not(test) : test
}
const vertical = anyOf([between(10, 13), (c) => c === 133 || c === 8232 || c === 8233]),
  horizontal = anyOf([
    blank,
    between(8192, 8202),
    (c) => c === 160 || c === 5760 || c === 6158 || c === 8239 || c === 8287 || c === 12288,
  ])
export function shorthand(letterOf: string): CharacterTest | undefined {
  switch (letterOf) {
    case 'd':
      return digit
    case 'D':
      return not(digit)
    case 'w':
      return isWordPart
    case 'W':
      return not(isWordPart)
    case 's':
      return space
    case 'S':
      return not(space)
    case 'h':
      return horizontal
    case 'H':
      return not(horizontal)
    case 'v':
      return vertical
    case 'V':
      return not(vertical)
    case 'N':
      return inLine
  }
  return undefined
}
const properties: Readonly<Record<string, RegExp>> = {
  L: /^\p{L}$/u,
  Lu: /^\p{Lu}$/u,
  Ll: /^\p{Ll}$/u,
  Lt: /^\p{Lt}$/u,
  Lm: /^\p{Lm}$/u,
  Lo: /^\p{Lo}$/u,
  M: /^\p{M}$/u,
  Mn: /^\p{Mn}$/u,
  Mc: /^\p{Mc}$/u,
  Me: /^\p{Me}$/u,
  N: /^\p{N}$/u,
  Nd: /^\p{Nd}$/u,
  Nl: /^\p{Nl}$/u,
  No: /^\p{No}$/u,
  P: /^\p{P}$/u,
  Pc: /^\p{Pc}$/u,
  Pd: /^\p{Pd}$/u,
  Ps: /^\p{Ps}$/u,
  Pe: /^\p{Pe}$/u,
  Pi: /^\p{Pi}$/u,
  Pf: /^\p{Pf}$/u,
  Po: /^\p{Po}$/u,
  S: /^\p{S}$/u,
  Sm: /^\p{Sm}$/u,
  Sc: /^\p{Sc}$/u,
  Sk: /^\p{Sk}$/u,
  So: /^\p{So}$/u,
  Z: /^\p{Z}$/u,
  Zs: /^\p{Zs}$/u,
  Zl: /^\p{Zl}$/u,
  Zp: /^\p{Zp}$/u,
  C: /^\p{C}$/u,
  Cc: /^\p{Cc}$/u,
  Cf: /^\p{Cf}$/u,
  Latin: /^\p{Script=Latin}$/u,
  Greek: /^\p{Script=Greek}$/u,
  Cyrillic: /^\p{Script=Cyrillic}$/u,
  Han: /^\p{Script=Han}$/u,
  Hiragana: /^\p{Script=Hiragana}$/u,
  Katakana: /^\p{Script=Katakana}$/u,
  Hangul: /^\p{Script=Hangul}$/u,
  Arabic: /^\p{Script=Arabic}$/u,
  Hebrew: /^\p{Script=Hebrew}$/u,
  Thai: /^\p{Script=Thai}$/u,
  Devanagari: /^\p{Script=Devanagari}$/u,
}
export function property(name: string): CharacterTest {
  const opposite = name.startsWith('^'),
    wanted = opposite ? name.slice(1) : name
  if (wanted === 'Any') return opposite ? not(anything) : anything
  const kind = Object.hasOwn(properties, wanted) ? properties[wanted] : undefined
  if (kind === undefined) throw new BadPattern(`There is no kind of character named ${wanted}`)
  const test: CharacterTest = (c) => kind.test(String.fromCodePoint(c))
  return opposite ? not(test) : test
}
const otherCase = (c: number): readonly number[] => {
  const text = String.fromCodePoint(c)
  return [text.toLowerCase(), text.toUpperCase()].flatMap((t) => {
    const code = t.codePointAt(0)
    return code !== undefined && String.fromCodePoint(code) === t ? [code] : []
  })
}
export const exactly =
  (code: number): CharacterTest =>
  (c) =>
    c === code
export const range = (from: number, to: number): CharacterTest => {
  if (from > to) throw new BadPattern('A range of characters ends before it starts')
  return between(from, to)
}
export const inAnyCase =
  (test: CharacterTest): CharacterTest =>
  (c) =>
    test(c) || otherCase(c).some(test)
