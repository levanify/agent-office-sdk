import { isRefusal } from '@office/core'
import { read } from '@office/doc'
import { expect, it } from 'vitest'
import { contextFrom, did, openedFrom } from '../documents/sample-document.ts'
import { longDocument } from './made-documents.ts'
import { duplicateSections, judgeOutline } from './outline-scroll.ts'

it('W02 W08 checks duplicate targets and the full scrolling budget for a 125-part outline [cap:DO-16]', () => {
  const file = openedFrom(longDocument(125))
  did(file, duplicateSections(), contextFrom('outline'))
  const result = read(file.reader, { what: 'outline', role: 'viewer', after: undefined, limit: 500, place: undefined })
  if (isRefusal(result)) throw new Error(result.message)
  const entries = result.outline?.filter((item) => item.depth !== undefined) ?? []
  expect(entries).toHaveLength(129)
  const [first, left, second, right] = entries
  expect(entries.slice(0, 4).map((row) => row.title.split(' ')[0])).toEqual(['Sales', 'Profit', 'Sales', 'Profit'])
  expect(left?.parent).toBe(first?.id)
  expect(right?.parent).toBe(second?.id)
  expect(left?.place).not.toBe(right?.place)
  expect(entries.at(-1)?.title).toContain('Part 125')
  const beat = 1000 / 60,
    normal = Array.from({ length: 300 }, () => beat)
  const trace = { intervals: [20, 30, ...normal], shown: 300, dropped: 0, before: normal, after: normal, busy: false }
  expect(judgeOutline(trace)).toMatchObject({ verdict: 'good', firstPicture: 50, missed: 0 })
  expect(judgeOutline(trace).samples).toHaveLength(300)
  expect(judgeOutline({ ...trace, intervals: [21, 30, ...normal] }).verdict).toBe('bad')
  expect(judgeOutline({ ...trace, intervals: [20, 30, ...normal.with(55, 34)] }).verdict).toBe('bad')
  expect(judgeOutline({ ...trace, intervals: [20, 30, ...normal.map(() => 20)] }).verdict).toBe('bad')
  expect(judgeOutline({ ...trace, shown: 298 }).verdict).toBe('not decided')
  expect(judgeOutline({ ...trace, dropped: 1 }).verdict).toBe('bad')
  expect(judgeOutline({ ...trace, intervals: [20, 30, ...normal.with(55, 34)], busy: true }).verdict).toBe(
    'not decided',
  )
  expect(() => judgeOutline({ ...trace, intervals: trace.intervals.slice(2) })).toThrow()
})
