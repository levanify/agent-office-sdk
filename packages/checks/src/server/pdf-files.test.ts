import { isRefusal, type OfficeActionClient } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { pdfEdits } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { good, idIn } from './test-office.ts'

const selection = ['4 0 R', '3 0 R']
const leaves = [
  { name: 'Last', pages: ['4 0 R'] },
  { name: 'First', pages: ['3 0 R'] },
]
function compare() {
  return pdfEdits(placedPdf(), async ({ id, editor, viewer, outsider, restart, next, record, download }) => {
    const deny = (name: string, expected: string, result: unknown) =>
      record(name, expected, isRefusal(result) ? result.refused : 'allowed')
    const read = async (who: OfficeActionClient, source: string) =>
      good(await who.act('fetch', { id: source, what: 'object', place: 'pdf.pages' }))
    const view = await read(editor, id)
    const split = {
      action: 'pdf.split',
      revision: view.revision,
      name: 'Pages',
      output: 'zip',
      partitions: leaves,
    } as const
    const source = { id, format: 'pdf' } as const
    const byPart = { ...source, pdfJob: split }
    const parts = good(await editor.act('download', byPart))
    record(
      'split lineage',
      true,
      leaves.every(({ name, pages }, i) => {
        const part = parts.pdfOutput?.[i],
          page = part?.pages[0]
        return (
          part?.name === name + '.pdf' &&
          part.omitted === 0 &&
          page?.id === id &&
          page.revision === view.revision &&
          page.page === pages[0]
        )
      }),
    )
    const bytes = async (address: unknown) => {
      const reply = await fetch(Schema.decodeUnknownSync(Schema.String)(address))
      expect(reply.status).toBe(200)
      return new Uint8Array(await reply.arrayBuffer())
    }
    const files = unpackFiles(await bytes(parts.url))
    record('split filenames', ['Last.pdf', 'First.pdf'], [...files.keys()])
    function geometry(data: Uint8Array) {
      const reader = good(openPdf(data))
      return good(reader.pageIndex()).map(({ angle }) => angle)
    }
    const last = files.get('Last.pdf')
    if (!last) throw Error('No final PDF page')
    record('split orientation', [[0], [90]], [...files.values()].map(geometry))
    const single = good(
      await editor.act('download', { ...source, pdfJob: { ...split, partitions: leaves.slice(0, 1), output: 'pdf' } }),
    )
    record('independent output', true, Buffer.from(last).equals(await bytes(single.url)))
    deny('requires editor', 'not_allowed', await viewer.act('download', byPart))
    deny('tenant', 'not_found', await outsider.act('download', byPart))
    deny('one PDF', 'invalid', await editor.act('download', { ...source, pdfJob: { ...split, output: 'pdf' } }))
    deny(
      'distinct names',
      'invalid',
      await editor.act('download', {
        ...source,
        pdfJob: {
          ...split,
          partitions: [
            { name: 'Leaf', pages: ['3 0 R'] },
            { name: 'leaf', pages: ['4 0 R'] },
          ],
        },
      }),
    )
    deny(
      'no overlap',
      'invalid',
      await editor.act('download', {
        ...source,
        pdfJob: { ...split, partitions: [...leaves, { name: 'Again', pages: ['4 0 R'] }] },
      }),
    )
    deny('mixed format', 'invalid', await editor.act('download', { ...byPart, format: 'original' }))
    deny(
      'no partial output',
      'deleted',
      await editor.act('download', {
        ...source,
        pdfJob: { ...split, partitions: [...leaves, { name: 'Missing', pages: ['9 0 R'] }] },
      }),
    )
    const other = idIn(good(await editor.act('create', { type: 'pdf', from: id, title: 'Second', changeId: next() })))
    const second = await read(editor, other)
    const combine = {
      action: 'pdf.combine',
      revision: view.revision,
      name: 'Together',
      pages: selection,
      files: [{ id: other, revision: second.revision, pages: ['3 0 R'] }],
    } as const
    const request = { ...source, pdfJob: combine }
    deny(
      'distinct sources',
      'invalid',
      await editor.act('download', { ...source, pdfJob: { ...combine, files: [{ id, revision: view.revision }] } }),
    )
    const merged = good(await editor.act('download', request))
    const output = merged.pdfOutput?.[0]
    record(
      'combined lineage',
      true,
      output?.name === 'Together.pdf' &&
        output.pages.length === 3 &&
        output.pages.every(
          (p, i) => p.id === (i < 2 ? id : other) && p.page === (selection[i] ?? '3 0 R') && p.revision === 0,
        ),
    )
    const body = await bytes(merged.url)
    record('combined orientation', [0, 90, 90], geometry(body))
    const again = good(await editor.act('download', request))
    record('repeatable', true, Buffer.from(body).equals(await bytes(again.url)))
    const race = good(await editor.act('download', request))
    const replies = await Promise.all([
      fetch(Schema.decodeUnknownSync(Schema.String)(race.url)),
      fetch(Schema.decodeUnknownSync(Schema.String)(race.url)),
    ])
    record('one consumption', 1, replies.filter((r) => r.ok).length)
    await Promise.all(replies.map((r) => r.arrayBuffer()))
    const expired = good(await editor.act('download', request))
    good(
      await editor.act('edit', {
        id: other,
        baseRevision: second.revision,
        exactRevision: true,
        request: second.request,
        seen: [second.seen],
        changeId: next(),
        edits: [{ edit: 'rotatePages', ids: ['3 0 R'], angle: 0 }],
      }),
    )
    deny('changed secondary', 'changed_since', await editor.act('download', request))
    record('invalidated secondary', false, (await fetch(Schema.decodeUnknownSync(Schema.String)(expired.url))).ok)
    record('input untouched', true, (await download(editor, 'original')).equals(placedPdf()))
    const pending = good(await editor.act('download', byPart))
    const resumed = await restart()
    record('across restart', true, unpackFiles(await bytes(pending.url)).has('First.pdf'))
    record('no source revision', view.revision, (await read(resumed, id)).revision)
  })
}
it('L09 builds independent PDF outputs and checks source revisions through the installed SDK [cap:PD-23] [cap:PD-24] [cap:ACTION-DOWNLOAD]', async () => {
  expect((await compare().sdk()).at(-1)).toBe(0)
}, 180_000)
it('L09 matches PDF file jobs, refusals and atomic delivery on HTTP and MCP [cap:PD-23] [cap:PD-24] [cap:ACTION-DOWNLOAD]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 240_000)
