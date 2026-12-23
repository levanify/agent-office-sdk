import { afterTheStart, missedFrames, verdictOn } from '../sheet-editor/shown-frames.ts'

export function duplicateSections() {
  const parent = { paragraph: 'Sales', named: 'Heading 1' },
    child = { paragraph: 'Profit', named: 'Heading 3' }
  return [{ edit: 'insertBlocks', where: 'start', blocks: [parent, child, parent, child] }]
}

interface OutlineTrace {
  readonly intervals: readonly number[]
  readonly shown: number
  readonly dropped: number
  readonly before: readonly number[]
  readonly after: readonly number[]
  readonly busy: boolean
}

export function judgeOutline({ intervals, shown, dropped, before, after, busy }: OutlineTrace) {
  const { firstPicture, startedLate, gaps } = afterTheStart(intervals, 50)
  if (
    [before, gaps, after].some((series) => series.length !== 300) ||
    [...before, ...intervals, ...after].some((value) => !Number.isFinite(value) || value < 0)
  )
    throw new Error('The outline run needs 300 complete intervals after startup and in both controls')
  const missed = Math.max(missedFrames(gaps), dropped)
  const calm = !busy && missedFrames(before) === 0 && missedFrames(after) === 0
  const verdict = verdictOn({ made: gaps.length, shown, missed, allowed: 0, calm, startedLate })
  return { verdict, firstPicture, missed, calm, samples: gaps.map((ms) => missedFrames([ms])) }
}
