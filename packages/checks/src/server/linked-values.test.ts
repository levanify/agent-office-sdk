import { expect, it } from 'vitest'
import { judgeUpdatedLinks } from './linked-values.ts'

it('H03 distinguishes the linked statement and chart from matching request or object IDs [cap:CMD-DECK-UPDATE-LINKS] [cap:CMD-DOCUMENT-UPDATE-LINKS]', () => {
  const title = { kind: 'title', place: 'Slide 1/Title 1', text: 'Revenue grew 777' }
  const chart = {
    kind: 'chart',
    place: 'Slide 2/Growth',
    text: 'A column chart\nLabel | Cloud\n2024 | 310\n2025 | 777',
  }
  expect(() =>
    judgeUpdatedLinks({ request: 'q_320', seen: 'q_320.1', text: [{ ...title, id: 's_320' }, chart] }),
  ).not.toThrow()
  expect(() => judgeUpdatedLinks({ request: 'q_777', text: [title] })).toThrow()
  expect(() => judgeUpdatedLinks({ request: 'q_777', text: [chart] })).toThrow()
  expect(() => judgeUpdatedLinks({ text: [title, { ...chart, text: '2024 | 777\n2025 | 310' }] })).toThrow()
  expect(() => judgeUpdatedLinks({ text: [title, chart, { ...title, text: '320' }] })).toThrow()
  expect(() => judgeUpdatedLinks({ text: [{ ...title, text: 'Revenue grew 7777' }, chart] })).toThrow()
  expect(() => judgeUpdatedLinks({ text: [title, chart, { text: 123 }] })).toThrow()
})
