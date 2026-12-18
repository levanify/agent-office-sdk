import { describe, expect, it } from 'vitest'
import { numberText } from './number-text.ts'

describe('numbers of pages, lists and footnotes', () => {
  it.each([
    ['lowerRoman', [1, 4, 9, 14, 1999], ['i', 'iv', 'ix', 'xiv', 'mcmxcix']], ['upperLetter', [1, 26, 27, 53], ['A', 'Z', 'AA', 'AAA']], ['ordinal', [1, 2, 3, 11, 21, 112], ['1st', '2nd', '3rd', '11th', '21st', '112th']],
    ['cardinalText', [5, 21, 100, 1042], ['Five', 'Twenty-one', 'One hundred', 'One thousand forty-two']], ['ordinalText', [1, 12, 20, 101], ['First', 'Twelfth', 'Twentieth', 'One hundred first']],
    ['chineseCounting', [1, 10, 15, 20, 42], ['一', '十', '十五', '二十', '四十二']], ['decimalZero', [0, 9, 10], ['00', '09', '10']], ['bullet', [3], ['']], ['a look nobody knows', [7], ['7']],
  ] as const)('W02 writes numbers in the look %s', (look, numbers, said) => {
    expect(numbers.map((n) => numberText(n, look))).toEqual(said)
  })
})
