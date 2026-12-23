import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read } from '../public.ts'

const host = { context: shelfContext }
const boundaries = {
  characters: new Intl.Segmenter('en', { granularity: 'grapheme' }),
  words: new Intl.Segmenter('en', { granularity: 'word' }),
}
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function paper() {
  const file = documents.create('Counts', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'Scope', named: 'Heading 1' },
          { paragraph: 'Café, 東京 and 👩‍👩‍👧.' },
          { paragraph: 'Method', named: 'Heading 1' },
          { paragraph: 'Two words' },
        ],
      },
      { edit: 'addFootnote', at: 'paragraph 4', text: 'Three more words' },
    ]),
  )
  return file
}
type Paper = ReturnType<typeof paper>
const answer = (file: Paper, of: string, role: 'viewer' | 'editor' = 'viewer') =>
  read(openSnapshot(done(file.save())), {
    what: 'object',
    place: 'Word count of ' + of,
    after: undefined,
    limit: 10,
    role,
    boundaries,
  })
function count(file: Paper, of: string) {
  const found = answer(file, of)
  return isRefusal(found) ? undefined : found.objects?.[0]?.wordCount
}

it('W08 counts the document, one heading and one paragraph for a reader and leaves notes out unless asked [cap:DO-07]', () => {
  const file = paper()
  expect(count(file, 'paragraph 2')).toEqual({ words: 3, characters: 15, withoutSpaces: 12 })
  expect(count(file, 'Scope')).toEqual({ words: 4, characters: 20, withoutSpaces: 17 })
  expect(count(file, 'paragraph 4')).toEqual({ words: 2, characters: 9, withoutSpaces: 8 })
  expect(count(file, 'Document')).toEqual({ words: 7, characters: 35, withoutSpaces: 31 })
  expect(count(file, 'Document with notes')).toEqual({ words: 10, characters: 51, withoutSpaces: 45 })
  done(file.edit([{ edit: 'setText', at: 'paragraph 4', part: { find: 'Two' }, text: 'Twenty' }]))
  expect(count(file, 'Method')).toEqual({ words: 3, characters: 18, withoutSpaces: 17 })
  done(file.undo())
  expect(count(file, 'Document')).toEqual({ words: 7, characters: 35, withoutSpaces: 31 })
})
it('W08 refuses to count a place that is not there [cap:DO-07]', () => {
  const file = paper()
  expect(count(file, 'section 1')).toEqual({ words: 7, characters: 35, withoutSpaces: 31 })
  expect(answer(file, 'paragraph 9')).toHaveProperty('refused', 'invalid')
  expect(answer(file, 'section 4')).toHaveProperty('refused', 'invalid')
})
