import { describe, expect, it } from 'vitest'
import { partsOf } from './long-text.ts'

describe('long text in parts', () => {
  it('R05 leaves a short text alone', () => {
    expect(partsOf('Net debt', 'k_1')).toEqual([{ place: 'k_1', text: 'Net debt' }])
    expect(partsOf('', 'k_1')).toEqual([{ place: 'k_1', text: '' }])
  })
  it.each([['words', Array.from({ length: 5_000 }, (_, i) => `w${i}`).join(' ')], ['no blanks', 'x'.repeat(9_001)], ['signs of two halves', '\u{1F600}'.repeat(5_000)], ['exactly one part', 'y'.repeat(4_000)]])('R05 keeps all of a long text of %s, each part short enough and whole', (_what, text) => {
    const parts = partsOf(text, 'k_1')
    let at = 0, end = 0
    for (const p of parts) { at = text.lastIndexOf(p.text, end); expect(at).toBeGreaterThanOrEqual(0); end = Math.max(end, at + p.text.length) }
    expect(end).toBe(text.length)
    expect(parts.every((p) => p.text.length <= 4_000 && p.text.isWellFormed())).toBe(true)
    expect(parts.map((p) => p.place)).toEqual(parts.map((_, i) => (i === 0 ? 'k_1' : `k_1/part-${i + 1}`)))
  })
  it('R05 finds words that stand across the end of a part', () => {
    const parts = partsOf(`${'a '.repeat(1_995)}net debt of the group ${'b '.repeat(2_000)}`, 'k_1')
    expect(parts.some((p) => p.text.includes('net debt of the group'))).toBe(true)
  })
})
