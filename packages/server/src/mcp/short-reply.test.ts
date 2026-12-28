import { expect, it } from 'vitest'
import { shortReply } from './short-reply.ts'

it('T18 leaves out what an agent can tell from the rest of a cell', () => {
  const reply = {
    range: 'Plan!A1:D3',
    cells: [
      [
        { state: 'empty' },
        { state: 'typed', value: 2 },
        { state: 'calculated', value: 4, formula: '=B1*2' },
        { state: 'empty' },
      ],
      [{ state: 'empty' }, { state: 'empty' }, { state: 'empty' }, { state: 'empty' }],
      [
        { state: 'saved', value: 3, formula: '=B1+1' },
        { state: 'calculated', value: 4 },
        { state: 'empty', watched: true },
        { state: 'missing', formula: '=NOW()' },
      ],
    ],
  }
  expect(shortReply(reply)).toEqual({
    pictures: [],
    told: {
      range: 'Plan!A1:D3',
      cells: [
        [{}, { value: 2 }, { value: 4, formula: '=B1*2' }],
        [],
        [
          { state: 'saved', value: 3, formula: '=B1+1' },
          { state: 'calculated', value: 4 },
          { watched: true },
          { state: 'missing', formula: '=NOW()' },
        ],
      ],
    },
  })
})
it('T18 gives a picture once, as a picture', () => {
  expect(shortReply({ id: 'a_1', picture: 'iVBO' })).toEqual({ pictures: ['iVBO'], told: { id: 'a_1' } })
  const several = [
    { place: 'slide 1', picture: 'one', notExact: ['a font'] },
    { place: 'slide 2', picture: 'two' },
  ]
  expect(shortReply({ pictures: several })).toEqual({
    pictures: ['one', 'two'],
    told: { pictures: [{ place: 'slide 1', notExact: ['a font'] }, { place: 'slide 2' }] },
  })
})
it('T18 leaves other replies as they are', () => {
  for (const reply of [{ results: [] }, { cells: 'none' }, { pictures: [{ place: 'slide 1' }] }])
    expect(shortReply(reply)).toEqual({ pictures: [], told: reply })
})
