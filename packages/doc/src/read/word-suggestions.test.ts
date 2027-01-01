import { taking, isRefusal, type Refusal, type Role } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { documents, openSnapshot, read } from '../public.ts'

const host = { context: shelfContext }
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const Suggestion = taking({
  language: Schema.Literals(['en-US', 'en-GB']),
  kind: Schema.Literals(['spelling', 'repetition', 'regional']),
  original: Schema.String,
  replacement: Schema.String,
  from: Schema.Finite,
  to: Schema.Finite,
})
function letter() {
  const file = documents.create('Letter', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'Budget', named: 'Heading 1' },
          { paragraph: 'Teh color of of Adn' },
          { paragraph: 'Annex', named: 'Heading 1' },
          { paragraph: 'We recieve teh sum' },
        ],
      },
      { edit: 'setTextStyle', at: 'paragraph 2', part: { find: 'Adn' }, style: { language: 'x-none' } },
      { edit: 'setText', at: 'paragraph 4', part: { find: 'sum' }, text: 'buget', tracked: true },
    ]),
  )
  return file
}
type Letter = ReturnType<typeof letter>
const ask = (file: Letter, place: string, role: Role = 'editor', limit = 10, after?: string) =>
  read(openSnapshot(done(file.save())), { what: 'object', place: 'Proofing ' + place, after, limit, role })
function fixes(file: Letter, place: string) {
  const answer = ask(file, place)
  if (isRefusal(answer)) return []
  return (answer.objects ?? []).map(({ id, place, text }) => ({
    id,
    place,
    ...Schema.decodeUnknownSync(Suggestion)(JSON.parse(text)),
  }))
}

it('W01 suggests spelling, repetition and regional corrections with an address that setText accepts [cap:DO-08]', () => {
  const file = letter()
  expect(fixes(file, 'en-GB of Budget').map((f) => [f.place, f.kind, f.original, f.replacement])).toEqual([
    ['paragraph 2', 'spelling', 'Teh', 'The'],
    ['paragraph 2', 'regional', 'color', 'colour'],
    ['paragraph 2', 'repetition', ' of', ''],
  ])
  const all = fixes(file, 'en-US of Document')
  expect(all.map((f) => f.original)).toEqual(['Teh', ' of', 'recieve', 'teh'])
  const [first, , third] = all
  if (first === undefined || third === undefined) throw new Error('Missing suggestions')
  done(file.edit([{ edit: 'setText', at: third.id, text: third.replacement }]))
  expect(done(file.read({ place: 'paragraph 4' })).text?.[0]?.text).toBe('We receive teh buget')
  expect(file.edit([{ edit: 'setText', at: third.id, text: third.replacement }])).toHaveProperty('refused', 'invalid')
  expect(fixes(file, 'en-US of paragraph 4').map((f) => f.original)).toEqual(['teh'])
  done(file.undo())
  expect(fixes(file, 'en-US of paragraph 4').map((f) => f.original)).toEqual(['recieve', 'teh'])
})
it('W07 gives suggestions page by page to editors only and refuses an unknown language or place [cap:DO-08]', () => {
  const file = letter()
  expect(fixes(file, 'en-US of Document')).toHaveLength(4)
  const first = done(ask(file, 'en-US of Document', 'owner', 3))
  expect(first.objects).toHaveLength(3)
  expect(first.next).toBe('3')
  expect(done(ask(file, 'en-US of Document', 'owner', 3, first.next)).objects).toHaveLength(1)
  for (const role of ['viewer', 'commenter'] as const)
    expect(ask(file, 'en-US of Document', role)).toHaveProperty('refused', 'not_allowed')
  for (const place of ['fr-FR of Document', 'en-US of paragraph 12', 'en-US'])
    expect(ask(file, place)).toHaveProperty('refused', 'invalid')
})
