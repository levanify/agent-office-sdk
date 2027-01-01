import { Effect } from 'effect'
import { expect, it } from 'vitest'
import { failureFrom } from '../connection/failure.ts'
import { nothingSent, uploading, type Locked, type UploadNews, type Uploading } from './uploading.ts'

const after = (...news: readonly UploadNews[]): Uploading => news.reduce(uploading, nothingSent())
const failure = failureFrom(new Error('The line broke'))
const asks = (name: string): Locked => ({ name, open: () => Effect.void, leave: () => undefined })

it('F02 keeps what failed on screen until something else is sent, and never forgets what is still on its way', () => {
  const both = after({ now: 'sends', names: ['a.xlsx', 'b.docx'] }, { now: 'failed', name: 'b.docx', failure })
  expect(both.sending).toEqual([
    { name: 'a.xlsx', failure: undefined },
    { name: 'b.docx', failure },
  ])
  const more = uploading(both, { now: 'sends', names: ['c.pptx'] })
  expect(more.sending.map(({ name }) => name)).toEqual(['a.xlsx', 'c.pptx'])
  expect(uploading(more, { now: 'arrived', name: 'a.xlsx' }).sending.map(({ name }) => name)).toEqual(['c.pptx'])
  expect(uploading(both, { now: 'cleared' }).sending).toEqual([{ name: 'a.xlsx', failure: undefined }])
})
it('F02 asks for the password of each locked file by itself, also when two have the same name [cap:DO-65]', () => {
  const first = asks('pay.xlsx'),
    second = asks('pay.xlsx'),
    two = after({ now: 'locked', file: first }, { now: 'locked', file: second })
  const left = uploading(two, { now: 'answered', file: first }).locked
  expect([left.length, left[0] === second]).toEqual([1, true])
})
it('F02 gathers the files that came back and drops the question once it is cleared', () => {
  const back = (file: string) => ({ name: file, file, draft: 'd' }),
    two = after({ now: 'cameBack', files: [back('a')] }, { now: 'cameBack', files: [back('b')] })
  expect(two.back.map(({ file }) => file)).toEqual(['a', 'b'])
  expect(uploading(two, { now: 'cleared' }).back).toEqual([])
})
