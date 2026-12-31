import type { OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { ordinaryPdf, readingPdfs } from './ordinary-pdf.cases.ts'
import { pdfEdits } from './pdf-edits.ts'
import { good, idIn } from './test-office.ts'

const pdfium = await readingPdfs()
const Row = Schema.Struct({
  letters: Schema.Struct({
    text: Schema.String,
    start: Schema.Finite,
    y: Schema.Finite,
    height: Schema.Finite,
    at: Schema.Array(Schema.Finite),
  }),
})
const Mark = Schema.Struct({ markup: Schema.Struct({ kind: Schema.String, quads: Schema.Array(Schema.Unknown) }) })

it('L09 reads where every letter is, marks a run of them, and takes the mark away again [cap:PD-29] [cap:CMD-PDF-REMOVE-ANNOTATION]', async () => {
  const seen = await pdfEdits(
    await ordinaryPdf([['Invoice for Harbour Cafe', 'Total due: 100 euro']]),
    async ({ id, editor, viewer, next, record }) => {
      const read = async (place: string) => good(await viewer.act('fetch', { id, what: 'object', place }))
      const rows = ((await read('pdf.letters 1')).objects ?? []).map(
        (item) => Schema.decodeUnknownSync(Row)(item.pdf).letters,
      )
      record(
        'rows',
        ['Invoice for Harbour Cafe', 'Total due: 100 euro'],
        rows.map((row) => row.text),
      )
      record(
        'one edge more than letters',
        [true, true],
        rows.map((row) => row.at.length === row.text.length + 1),
      )
      record(
        'letters before each row',
        [0, 21],
        rows.map((row) => row.start),
      )
      record(
        'left to right',
        true,
        rows.every((row) => row.at.every((x, i) => i === 0 || x >= (row.at[i - 1] ?? 0))),
      )
      const edit = async (
        who: OfficeActionClient,
        change: Readonly<Record<string, unknown>> & { readonly edit: string },
      ) => {
        const seen = good(await who.act('fetch', { id, what: 'object', place: 'page 1' }))
        return who.act('edit', {
          id,
          baseRevision: seen.revision,
          request: seen.request,
          seen: [seen.seen],
          changeId: next(),
          edits: [{ ...change, revision: seen.revision }],
        })
      }
      const marks = async () => ((await read('pdf.markup 1')).objects ?? []).map((item) => item.id)
      good(
        await edit(editor, {
          edit: 'highlight',
          page: 1,
          letters: { start: 21, count: 9 },
          color: '#FFD94A',
        }),
      )
      const [mark] = (await read('pdf.markup 1')).objects ?? []
      record('nine letters marked', 9, Schema.decodeUnknownSync(Mark)(mark?.pdf).markup.quads.length)
      const taken = good(await edit(editor, { edit: 'removeAnnotation', id: mark?.id }))
      record('mark gone', [], await marks())
      good(await editor.act('undo', { of: [idIn(taken, 'change')], changeId: next() }))
      record('mark back after undo', [mark?.id], await marks())
    },
    undefined,
    pdfium,
  ).http()
  expect(seen).toHaveLength(7)
}, 120_000)
