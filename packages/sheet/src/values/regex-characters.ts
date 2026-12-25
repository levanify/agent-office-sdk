import { BadPattern, type CharacterTest } from './regex-parts.ts'

type Ranges = readonly (readonly [from: number, to: number])[]
const inRanges =
  (ranges: Ranges): CharacterTest =>
  (c) =>
    ranges.some(([from, to]) => c >= from && c <= to)
export const anyOf =
  (tests: readonly CharacterTest[]): CharacterTest =>
  (c) =>
    tests.some((test) => test(c))
export const not =
  (test: CharacterTest): CharacterTest =>
  (c) =>
    !test(c)
const isDigit: CharacterTest = (c) => c >= 48 && c <= 57
const isSpace: CharacterTest = (c) => c === 32 || (c >= 9 && c <= 13)
const isVertical: CharacterTest = (c) => (c >= 10 && c <= 13) || c === 133 || c === 8232 || c === 8233
const isHorizontal: CharacterTest = (c) =>
  c === 32 || c === 9 || (c >= 8192 && c <= 8202) || [160, 5760, 6158, 8239, 8287, 12_288].includes(c)
export const isWordPart: CharacterTest = (c) => isDigit(c) || (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || c === 95
export const isLineBreak: CharacterTest = (c) => c === 10
export const anything: CharacterTest = () => true
export const notLineBreak: CharacterTest = (c) => c !== 10

const named: ReadonlyMap<string, Ranges> = new Map<string, Ranges>([
  [
    'alpha',
    [
      [65, 90],
      [97, 122],
    ],
  ],
  ['digit', [[48, 57]]],
  [
    'alnum',
    [
      [48, 57],
      [65, 90],
      [97, 122],
    ],
  ],
  ['upper', [[65, 90]]],
  ['lower', [[97, 122]]],
  [
    'space',
    [
      [9, 13],
      [32, 32],
    ],
  ],
  [
    'blank',
    [
      [9, 9],
      [32, 32],
    ],
  ],
  [
    'punct',
    [
      [33, 47],
      [58, 64],
      [91, 96],
      [123, 126],
    ],
  ],
  [
    'word',
    [
      [48, 57],
      [65, 90],
      [95, 95],
      [97, 122],
    ],
  ],
  [
    'xdigit',
    [
      [48, 57],
      [65, 70],
      [97, 102],
    ],
  ],
  [
    'cntrl',
    [
      [0, 31],
      [127, 127],
    ],
  ],
  ['print', [[32, 126]]],
  ['graph', [[33, 126]]],
  ['ascii', [[0, 127]]],
])
export function namedCharacters(name: string): CharacterTest {
  const wanted = name.startsWith('^') ? name.slice(1) : name,
    ranges = named.get(wanted)
  if (ranges === undefined) throw new BadPattern(`There is no kind of character named ${wanted}`)
  return name.startsWith('^') ? not(inRanges(ranges)) : inRanges(ranges)
}
export function shorthand(letter: string): CharacterTest | undefined {
  switch (letter) {
    case 'd':
      return isDigit
    case 'D':
      return not(isDigit)
    case 'w':
      return isWordPart
    case 'W':
      return not(isWordPart)
    case 's':
      return isSpace
    case 'S':
      return not(isSpace)
    case 'h':
      return isHorizontal
    case 'H':
      return not(isHorizontal)
    case 'v':
      return isVertical
    case 'V':
      return not(isVertical)
    case 'N':
      return notLineBreak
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
  return (c) => c >= from && c <= to
}
export const inAnyCase =
  (test: CharacterTest): CharacterTest =>
  (c) =>
    test(c) || otherCase(c).some(test)
