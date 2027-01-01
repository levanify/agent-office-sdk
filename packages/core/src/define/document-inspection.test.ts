import { Result } from 'effect'
import { expect, it } from 'vitest'
import { readAs } from './read-as.ts'
import { inspectedObjects } from './content-fields.ts'

const item = { id: 'k_123', place: 'paragraph 1', kind: 'paragraph', text: 'Review' }
const accepts = (extra: Readonly<Record<string, unknown>>) => readAs(inspectedObjects, [{ ...item, ...extra }])

it('T13 carries paragraph settings in an object reply, lets a later word through and refuses a value of the wrong kind [cap:DO-03] [cap:DO-04] [cap:DO-09]', () => {
  const plain = { align: 'left', indent: 0, firstLine: -18, spaceBefore: 0, spaceAfter: 8, lineSpacing: 1.25 }
  const tabs = [{ at: 90, align: 'decimal', leader: 'dot' }]
  const documentParagraph = {
    ...plain,
    tabs,
    lines: { above: { width: 1, colour: '#325784', kind: 'single' } },
    later: 1,
  }
  expect(Result.getOrUndefined(accepts({ documentParagraph }))).toEqual([{ ...item, documentParagraph }])
  expect(Result.isSuccess(accepts({ documentParagraph: { ...plain, align: 'both' } }))).toBe(true)
  for (const wrong of [
    { align: 7 },
    { lineSpacing: 0 },
    { lineSpacing: { least: true } },
    { tabs: [{ at: 'one inch', align: 'left' }] },
    { fill: 'blue' },
  ])
    expect(Result.isSuccess(accepts({ documentParagraph: { ...plain, ...wrong } }))).toBe(false)
})
it('T13 carries section settings and counts in an object reply and refuses impossible ones [cap:DO-07] [cap:DO-17] [cap:DO-20]', () => {
  const documentSection = {
    number: 2,
    paper: { width: 595.3, height: 841.9 },
    direction: 'portrait',
    margins: { top: 60, bottom: 60, left: 72, right: 72, header: 36, footer: 36 },
    gutter: 0,
    gutterSide: 'left',
    mirrored: false,
    columns: [{ width: 451.3, after: 0 }],
    columnLine: false,
    starts: 'next page',
    pageNumbers: { look: '1', start: 4 },
    runningHeads: [{ kind: 'header', pages: 'others', text: 'Usual', inherited: true }],
  }
  const wordCount = { words: 3, characters: 14, withoutSpaces: 11 }
  expect(Result.getOrUndefined(accepts({ documentSection, wordCount }))).toEqual([
    { ...item, documentSection, wordCount },
  ])
  for (const wrong of [{ number: 0 }, { columns: [] }, { starts: 2 }, { pageNumbers: { look: 1 } }])
    expect(Result.isSuccess(accepts({ documentSection: { ...documentSection, ...wrong } }))).toBe(false)
  expect(Result.isSuccess(accepts({ wordCount: { ...wordCount, words: -1 } }))).toBe(false)
})
