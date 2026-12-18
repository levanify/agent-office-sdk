import { describe, expect, it } from 'vitest'
import { letterAfter, letterBefore, wholeLetter, withoutLastMark, wordAfter, wordAround, wordBefore } from './steps.ts'

const each = (text: string): readonly string[] => { const out: string[] = []; for (let at = 0; at < text.length;) { const next = letterAfter(text, at); out.push(text.slice(at, next)); at = next } return out }
const family = '\u{1f468}\u200d\u{1f469}\u200d\u{1f467}', flag = '\u{1f1f8}\u{1f1ec}', thumb = '\u{1f44d}\u{1f3fd}', accent = 'e\u0301'

describe('one step for what the eye sees as one', () => {
  it('W08 steps over a family, a flag, a skin colour and an accent as one letter', () => {
    const text = `a${family}${flag}${thumb}${accent}b`, letters = each(text)
    expect(letters).toEqual(['a', family, flag, thumb, accent, 'b'])
    let at = text.length
    const back: string[] = []
    while (at > 0) { const next = letterBefore(text, at); back.unshift(text.slice(next, at)); at = next }
    expect(back).toEqual(letters)
  })
  it('W08 puts a caret that landed inside such a letter at its start', () => {
    const text = `x${family}y`
    expect(Array.from({ length: text.length + 1 }, (_, at) => wholeLetter(text, at)).filter((at, i, all) => all.indexOf(at) === i)).toEqual([0, 1, text.length - 1, text.length])
    expect(wholeLetter('plain', 3)).toBe(3)
    expect(wholeLetter('e\u0301', 1)).toBe(0)
  })
  it('K46 takes back one accent or one part of a letter at a time, and a picture as a whole, as a text field in Chrome does', () => {
    const left = (text: string): readonly string[] => { const out: string[] = []; for (let now = text; now !== '';) { const at = letterBefore(now, now.length); now = now.slice(0, at) + withoutLastMark(now.slice(at)); out.push(now) } return out }
    expect(left(`a${family}${flag}${thumb}\u{1f4b5}1\ufe0f\u20e3`)).toEqual([`a${family}${flag}${thumb}\u{1f4b5}`, `a${family}${flag}${thumb}`, `a${family}${flag}`, `a${family}`, 'a', ''])
    expect(left(`f${accent}`)).toEqual(['fe', 'f', ''])
    expect(left('\u0e01\u0e33\u0915\u094d\u0937\u093f')).toEqual(['\u0e01\u0e33\u0915\u094d\u0937', '\u0e01\u0e33\u0915\u094d', '\u0e01\u0e33\u0915', '\u0e01\u0e33', '\u0e01', ''])
    expect(left('\u{20bb7}\u845b\u{e0100}')).toEqual(['\u{20bb7}', ''])
    expect(withoutLastMark('')).toBe('')
  })
  it('W08 finds a letter in a long text without reading all of it', () => {
    const text = `${'word '.repeat(40_000)}${family}`
    expect(letterBefore(text, text.length)).toBe(text.length - family.length)
  })
})
describe('words', () => {
  const text = 'Net income, up 12.5% (adjusted)  grew'
  it('W08 goes to the end of a word on a Mac, and to the start of the next one elsewhere', () => {
    expect(text.slice(0, wordAfter(text, 0, 'end'))).toBe('Net')
    expect(text.slice(wordAfter(text, 0, 'start'))).toBe(text.slice(4))
    expect(text.slice(wordBefore(text, text.length))).toBe('grew')
    expect(wordBefore(text, 4)).toBe(0)
    expect(wordAfter(text, text.length - 1, 'start')).toBe(text.length)
  })
  it('W08 chooses a word, also from its end, and Chinese words without spaces', () => {
    const at = (n: number): string => { const { from, to } = wordAround(text, n); return text.slice(from, to) }
    expect([at(5), at(10), at(17), at(text.length)]).toEqual(['income', 'income', '12.5', 'grew'])
    const chinese = '我们的收入增长了', { from, to } = wordAround(chinese, 4)
    expect(chinese.slice(from, to)).toBe('收入')
  })
})
