import { isRefusal, type OfficeActionClient, type actions } from '@office/core'
import { openPdfSource } from '@office/pdf'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { noise } from './noise-picture.ts'
import { ordinaryPdf, protectedPdf, readingPdfs } from './ordinary-pdf.cases.ts'
import { pdfEdits } from './pdf-edits.ts'
import { good, idIn } from './test-office.ts'

const pdfium = await readingPdfs()
const bytes = await ordinaryPdf([
  ['Invoice for Harbour Cafe', 'Total due: 100 euro'],
  ['Terms for Harbour Cafe', 'Pay within 30 days'],
])
const Shown = Schema.Struct({
  line: Schema.optional(
    Schema.Struct({ text: Schema.String, size: Schema.Finite, color: Schema.String, bold: Schema.Boolean }),
  ),
  picture: Schema.optional(
    Schema.Struct({ box: Schema.Struct({ x: Schema.Finite, width: Schema.Finite }), angle: Schema.Finite }),
  ),
})
const markOnly = 32
type Job = NonNullable<(typeof actions.download.input.Encoded)['pdfJob']>
type Edit = Readonly<Record<string, unknown>> & { readonly edit: string }

function trial(file: Uint8Array) {
  return pdfEdits(
    file,
    async ({ id, editor, viewer, outsider, next, record, restart, download }) => {
      const read = async (who: OfficeActionClient, page = 1) =>
        good(await who.act('fetch', { id, what: 'object', place: `pdf.content ${page}` }))
      type View = Awaited<ReturnType<typeof read>>
      const shown = (view: View) =>
        (view.objects ?? []).map((item) => ({ id: item.id, ...Schema.decodeUnknownSync(Shown)(item.pdf) }))
      const texts = (view: View) => shown(view).flatMap(({ line }) => (line === undefined ? [] : [line.text]))
      const idOf = (view: View, text: string) => shown(view).find(({ line }) => line?.text === text)?.id
      const edit = async (who: OfficeActionClient, make: (view: View) => Edit) => {
        const view = await read(who)
        const change = { ...make(view), revision: view.revision }
        return who.act('edit', {
          id,
          baseRevision: view.revision,
          request: view.request,
          seen: [view.seen],
          changeId: next(),
          edits: [change],
        })
      }
      const why = (reply: unknown) => (isRefusal(reply) ? reply.refused : 'accepted')
      const original = await read(viewer)
      record('lines', ['Invoice for Harbour Cafe', 'Total due: 100 euro'], texts(original))
      const notes = good(await viewer.act('fetch', { id, what: 'outline' })).notes ?? []
      record(
        'hints fit the file',
        [true, false],
        ['pdf.content', 'setTextBox'].map((word) => notes.some((note) => note.includes(word))),
      )
      record(
        'other tenant',
        'not_found',
        why(await outsider.act('fetch', { id, what: 'object', place: 'pdf.content 1' })),
      )
      record('no such page', 'invalid', why(await viewer.act('fetch', { id, what: 'object', place: 'pdf.content 3' })))
      const retotal = (view: View) => ({
        edit: 'editPageText',
        page: 1,
        lines: [{ id: idOf(view, 'Total due: 100 euro'), text: 'Total due: 250 euro', color: '#cc0000', bold: true }],
      })
      record('viewer edit', 'not_allowed', why(await edit(viewer, retotal)))
      const first = good(await edit(editor, retotal))
      record(
        'summary',
        true,
        first.changes?.some((item) => item.text === 'Changed text on page 1'),
      )
      const total = shown(await read(viewer)).find(({ line }) => line?.text.startsWith('Total'))?.line
      record('new text and look', ['Total due: 250 euro', '#CC0000', true], [total?.text, total?.color, total?.bold])
      const swap = { edit: 'replacePageText', query: 'Harbour Cafe', replacement: 'Quayside Bistro' }
      good(await edit(editor, () => swap))
      record(
        'replaced on both pages',
        ['Invoice for Quayside Bistro', 'Terms for Quayside Bistro'],
        [texts(await read(viewer))[0], texts(await read(viewer, 2))[0]],
      )
      const note = { edit: 'addPageText', page: 1, x: 60, y: 300, width: 200, text: 'Paid in full', size: 18 }
      good(await edit(editor, () => note))
      const data = noise(8)
      const upload = good(await editor.act('upload', { name: 'Logo.png', size: data.length, changeId: next() }))
      const sent = await fetch(idIn(upload, 'url'), {
        method: 'PUT',
        body: Buffer.from(data),
        headers: { 'content-type': 'application/octet-stream' },
      })
      record('upload', 200, sent.status)
      const box = { x: 60, y: 400, width: 80, height: 80 }
      const asset = idIn(upload, 'uploadId')
      good(await edit(editor, () => ({ edit: 'addPagePicture', page: 1, box, asset })))
      const picture = async (who: OfficeActionClient) =>
        shown(await read(who)).find((item) => item.picture !== undefined)
      record(
        'picture place',
        [60, 80],
        [(await picture(viewer))?.picture?.box.x, (await picture(viewer))?.picture?.box.width],
      )
      const turned = good(
        await edit(editor, (view) => ({
          edit: 'editPagePictures',
          page: 1,
          pictures: [{ id: shown(view).find((item) => item.picture !== undefined)?.id, angle: 90 }],
        })),
      )
      record('picture angle', 90, (await picture(viewer))?.picture?.angle)
      const letters = await edit(editor, () => ({ ...note, text: '漢字' }))
      record('letters without a font', 'unsupported', why(letters))
      const again = await restart()
      record('after a restart', true, texts(await read(again)).includes('Paid in full'))
      const undo = async (change: string) => good(await again.act('undo', { of: [change], changeId: next() }))
      await undo(idIn(turned, 'change'))
      record('undone turn', 0, (await picture(again))?.picture?.angle)
      const saved = pdfium.document(await download(again, 'pdf'))
      record('the saved file opens', true, saved !== undefined)
      record('original kept', true, (await download(again, 'original')).equals(Buffer.from(file)))
    },
    undefined,
    pdfium,
  )
}

it('L09 lets an agent rewrite text and place pictures on an ordinary PDF through the installed client [cap:PD-01]', async () => {
  expect((await trial(bytes).sdk()).at(-1)).toBe(true)
}, 120000)
it('L09 edits page text and pictures alike over HTTP and MCP, with refusals, restart and undo [cap:PD-01] [cap:CMD-PDF-EDIT-PAGE-TEXT] [cap:CMD-PDF-ADD-PAGE-TEXT] [cap:CMD-PDF-REPLACE-PAGE-TEXT] [cap:CMD-PDF-ADD-PAGE-PICTURE] [cap:CMD-PDF-EDIT-PAGE-PICTURES]', async () => {
  const [http, mcp] = await Promise.all([trial(bytes).http(), trial(bytes).mcp()])
  expect(http).toEqual(mcp)
}, 120000)
it('L09 splits and joins ordinary PDFs over HTTP with their text intact [cap:PD-01]', async () => {
  const seen = await pdfEdits(
    bytes,
    async ({ id, editor, next, record }) => {
      const pages = good(await editor.act('fetch', { id, what: 'object', place: 'pdf.pages' })).objects ?? []
      const [first = '', second = ''] = pages.map((page) => page.id)
      const output = async (pdfJob: Job) => {
        const reply = good(await editor.act('download', { id, format: 'pdf', pdfJob }))
        const file = good(
          openPdfSource(
            new Uint8Array(await (await fetch(Schema.decodeUnknownSync(Schema.String)(reply.url))).arrayBuffer()),
            undefined,
            undefined,
            pdfium,
          ),
        )
        return Array.from({ length: file.reader.count }, (_, i) => file.content?.read(i + 1)?.lines[0]?.text)
      }
      const partitions = [{ name: 'Second', pages: [second, first] }]
      const split = { action: 'pdf.split', revision: 0, name: 'Pages', output: 'pdf', partitions } as const
      record('pages in a new order', ['Terms for Harbour Cafe', 'Invoice for Harbour Cafe'], await output(split))
      const copy = idIn(good(await editor.act('create', { type: 'pdf', title: 'Copy', from: id, changeId: next() })))
      const files = [{ id: copy, revision: 0, pages: [second] }]
      const combine = { action: 'pdf.combine', revision: 0, name: 'Both', pages: [first], files } as const
      record('two files', ['Invoice for Harbour Cafe', 'Terms for Harbour Cafe'], await output(combine))
    },
    undefined,
    pdfium,
  ).http()
  expect(seen).toHaveLength(2)
}, 120000)
it('L09 respects what the author of a protected PDF allows [cap:PD-01]', async () => {
  const file = protectedPdf(pdfium, bytes, '', markOnly)
  const seen = await pdfEdits(
    file,
    async ({ id, editor, next, record }) => {
      const attempt = async (place: string, make: (revision: number) => Edit) => {
        const view = good(await editor.act('fetch', { id, what: 'object', place }))
        const seen = { baseRevision: view.revision, request: view.request, seen: [view.seen], changeId: next() }
        const reply = await editor.act('edit', { id, ...seen, edits: [make(view.revision)] })
        return isRefusal(reply) ? reply.refused : 'accepted'
      }
      const words = { edit: 'replacePageText', query: 'Total', replacement: 'Sum' }
      record('text is protected', 'unsupported', await attempt('pdf.content 1', (revision) => ({ ...words, revision })))
      const paths = [
        [
          { x: 60, y: 60, pressure: 0.5 },
          { x: 90, y: 90, pressure: 0.5 },
        ],
      ]
      const ink = { edit: 'ink', page: 1, paths, stroke: { color: '#CC0000', width: 2 } }
      record('marks are allowed', 'accepted', await attempt('page 1', (revision) => ({ ...ink, revision })))
    },
    undefined,
    pdfium,
  ).http()
  expect(seen).toEqual(['unsupported', 'accepted'])
}, 120000)
