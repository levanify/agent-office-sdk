import { isRefusal } from '@office/core'
import { doc, read } from '@office/doc'
import { expect, it } from 'vitest'
import { contextFrom, did, openedFrom } from '../documents/sample-document.ts'
import { codeWorkload } from './code-scroll.ts'
import { judgeOutline } from './outline-scroll.ts'

it('W08 checks literal source and scrolling controls on 128 alternating JSON and plain samples [cap:DO-10]', () => {
  const file = openedFrom(doc.empty('Source'))
  const { edits } = codeWorkload()
  did(file, edits, contextFrom('sample'))
  const first = file.reader.paragraphs.slice(0, 128)
  expect(first).toHaveLength(128)
  for (const [i, paragraph] of first.entries()) {
    const text = file.reader.inline(paragraph).text.replaceAll('\v', '\n')
    expect(text.split('\n')).toHaveLength(83)
    expect(text.startsWith('{\n\t"batch": ' + (i + 1) + ',  \n\n  "days": [')).toBe(true)
    expect(text.endsWith('  ]\n}  ')).toBe(true)
  }
  function colour(which: number) {
    const answer = read(file.reader, {
      what: 'object',
      role: 'viewer',
      after: undefined,
      limit: 1,
      place: 'paragraph ' + which,
    })
    if (isRefusal(answer)) throw Error(answer.message)
    return answer.objects?.[0]?.runs?.find((r) => r.from <= 3 && r.to > 3)?.colour?.toUpperCase()
  }
  expect([colour(1), colour(2), colour(127), colour(128)]).toEqual(['#8EC9FF', '#20262D', '#8EC9FF', '#20262D'])
  const normal = Array.from({ length: 300 }, () => 1000 / 60)
  const trace = { intervals: [20, 30, ...normal], shown: 300, dropped: 0, before: normal, after: normal, busy: false }
  expect(judgeOutline(trace)).toMatchObject({ verdict: 'good', firstPicture: 50, missed: 0 })
  expect(judgeOutline({ ...trace, dropped: 1 }).verdict).toBe('bad')
  expect(judgeOutline({ ...trace, before: normal.with(20, 48) }).calm).toBe(false)
  expect(() => judgeOutline({ ...trace, intervals: trace.intervals.slice(1) })).toThrow()
})
