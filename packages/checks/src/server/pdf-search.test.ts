import { taking, isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { pdfEdits } from './pdf-edits.ts'
import { selectablePdf } from './selectable-pdf.cases.ts'
import { good } from './test-office.ts'

const found = Schema.Struct({
  match: taking({
    text: Schema.String,
    quads: Schema.Array(Schema.Array(Schema.Finite).check(Schema.isBetweenLength(8, 8))),
  }),
})
const example = taking({
  what: Schema.Literal('object'),
  place: Schema.String.check(Schema.isStartingWith('pdf.search ')),
})
function compare() {
  return pdfEdits(selectablePdf(), async ({ id, viewer, editor, outsider, restart, record }) => {
    const outline = good(await viewer.act('fetch', { id, what: 'outline' }))
    const note = outline.notes?.find((text) => text.includes('pdf.search'))
    record('search discovery', true, note !== undefined)
    const instruction = Schema.decodeUnknownSync(Schema.String)(note)
    const demo = Schema.decodeUnknownSync(example)(JSON.parse(instruction.slice(instruction.indexOf('{'))))
    record('search example', 0, good(await viewer.act('fetch', { id, ...demo })).revision)
    const ask = (request: unknown) => ({ id, what: 'object' as const, place: 'pdf.search ' + JSON.stringify(request) })
    const query = ask({ query: 'ab' })
    const read = async (after?: string) =>
      good(await viewer.act('fetch', { ...query, limit: 1, ...(after === undefined ? {} : { after }) }))
    const first = await read()
    const matches = (reply: typeof first) =>
      reply.objects?.map(({ id: reference, place, pdf }) => [
        reference,
        place,
        pdf?.page,
        pdf?.width,
        pdf?.height,
        Schema.decodeUnknownSync(found)(pdf).match,
      ])
    const one = matches(first)
    record(
      'adjacent runs',
      [
        [
          '4 0 R',
          'page 1',
          1,
          100,
          200,
          {
            text: 'AB',
            quads: [
              [56, 40, 56, 52, 36, 52, 36, 40],
              [56, 52, 56, 64, 36, 64, 36, 52],
            ],
          },
        ],
      ],
      one,
    )
    record('retry', one, matches(await read()))
    const second = await read(Schema.decodeUnknownSync(Schema.String)(first.next))
    record(
      'second occurrence',
      [
        [56, 76, 56, 88, 36, 88, 36, 76],
        [56, 88, 56, 100, 36, 100, 36, 88],
      ],
      Schema.decodeUnknownSync(found)(second.objects?.[0]?.pdf).match.quads,
    )
    const third = await read(Schema.decodeUnknownSync(Schema.String)(second.next))
    record(
      'other page',
      [
        [
          '3 0 R',
          'page 2',
          2,
          80,
          80,
          {
            text: 'Ab',
            quads: [
              [10, 32, 16, 32, 16, 42, 10, 42],
              [16, 32, 22, 32, 22, 42, 16, 42],
            ],
          },
        ],
      ],
      matches(third),
    )
    record('end', true, third.next === undefined)
    const exact = ask({ query: 'Ab', pageRange: { first: 2, last: 2 }, options: { caseSensitive: true } })
    record('range and case', matches(third), matches(good(await editor.act('fetch', exact))))
    const hidden = good(await viewer.act('fetch', ask({ query: 'ZZ' })))
    record('outside crop', [], matches(hidden))
    record(
      'case sensitive',
      [],
      matches(good(await viewer.act('fetch', ask({ query: 'ab', options: { caseSensitive: true } })))),
    )
    for (const [name, request] of [
      ['missing word', { query: '' }],
      ['unknown field', { query: 'AB', limit: 5 }],
      ['bad range', { query: 'ab', pageRange: { first: 2, last: 1 } }],
      ['absent page', { query: 'ab', pageRange: { first: 1, last: 3 } }],
      ['bad options', { query: 'ab', options: { caseSensitive: 'true' } }],
    ] as const) {
      const result = await viewer.act('fetch', ask(request))
      record(name, 'invalid', isRefusal(result) ? result.refused : 'allowed')
    }
    const denied = await outsider.act('fetch', query)
    record('other tenant', 'not_found', isRefusal(denied) ? denied.refused : 'allowed')
    const reader = await restart()
    const saved = good(await reader.act('fetch', query))
    record('restart without mutation', [0, 3], [saved.revision, saved.objects?.length])
  })
}
it('L09 finds selectable PDF glyphs across adjacent runs with the installed client [cap:PD-04]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual([0, 3])
}, 120000)
it('L09 compares visible PDF searches, case, continuation, permission and restart over HTTP and MCP [cap:PD-04]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
