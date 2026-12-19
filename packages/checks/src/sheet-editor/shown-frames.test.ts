import { describe, expect, it } from 'vitest'
import { afterTheStart, missedFrames, verdictOn } from './shown-frames.ts'

const beat = 1_000 / 60, onTime = (count: number): readonly number[] => Array.from({ length: count }, () => beat)
describe('how the pictures of a second are counted', () => {
  it('K30 counts a picture that came late, also when the next one catches up', () => {
    expect(missedFrames([...onTime(100), beat + 15, beat - 15, ...onTime(100)])).toBe(1)
    expect(missedFrames([...onTime(50), beat + 15, beat - 15, ...onTime(50), beat + 15, beat - 15])).toBe(2)
    expect(missedFrames([...onTime(99), beat * 4, 0.1, 0.1, 0.1])).toBe(3)
    expect(missedFrames(onTime(300))).toBe(0)
  })
  it('K30 counts many pictures that are each a little late', () => {
    expect(missedFrames(Array.from({ length: 300 }, () => 20))).toBe(60)
    expect(missedFrames(Array.from({ length: 300 }, () => 24))).toBe(132)
  })
  it('K30 gives the first picture after a pause its own limit, and every later one none', () => {
    const judged = (gaps: readonly number[]): string => { const { startedLate, gaps: rest } = afterTheStart(gaps, 50); return verdictOn({ made: rest.length, shown: rest.length, missed: missedFrames(rest), allowed: 0, calm: true, startedLate }) }
    expect(judged([beat, 32, ...onTime(298)])).toBe('good')
    expect(judged([beat, 34, ...onTime(298)])).toBe('bad')
    expect(judged([34, beat, ...onTime(298)])).toBe('bad')
    expect(judged([beat, beat, 32, ...onTime(297)])).toBe('bad')
    expect(afterTheStart([beat, 20, 18], 50)).toEqual({ firstPicture: beat + 20, startedLate: false, gaps: [18] })
    expect(afterTheStart([45, beat], undefined)).toEqual({ firstPicture: 45 + beat, startedLate: false, gaps: [45, beat] })
  })
  it('K31 decides nothing when Chrome says that it showed fewer pictures than were made', () => {
    const all = { made: 300, shown: 300, missed: 0, allowed: 0, calm: true }
    expect(verdictOn(all)).toBe('good')
    for (const shown of [0, 150, 285, 298]) expect(verdictOn({ ...all, shown })).toBe('not decided')
    expect(verdictOn({ ...all, shown: 285, allowed: 150 })).toBe('not decided')
    expect(verdictOn({ ...all, shown: 290, missed: 10 })).toBe('bad')
    expect(verdictOn({ ...all, shown: 290, missed: 10, calm: false })).toBe('not decided')
  })
})
