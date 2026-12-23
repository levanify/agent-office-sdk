import { isRefusal, type OfficeActionClient } from '@office/core'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { formExample } from './form-example.cases.ts'
import { good, idIn } from './test-office.ts'

const command = { edit: 'fill', fieldId: 'f_5g0R', value: 'After' }
function compare() {
  const bytes = formExample()
  return pdfEdits(bytes, async ({ id, editor, viewer, outsider, peer, next, restart, download, record }) => {
    const ask = { id, what: 'object', place: 'pdf.fields' } as const
    const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
    const values = async (who: OfficeActionClient) => (await read(who)).objects?.map((item) => item.pdf?.field?.value)
    const based = async (who: OfficeActionClient) => {
      const page = await read(who)
      return {
        id,
        baseRevision: page.revision,
        exactRevision: true,
        request: page.request,
        seen: [page.seen],
        changeId: next(),
      }
    }
    const denied = (name: string, expected: string, result: unknown) =>
      record(name, expected, isRefusal(result) ? result.refused : 'accepted')
    const target = { id, what: 'capabilities', place: 'pdf.fill' } as const
    const op = good(await editor.act('fetch', target)).operations?.[0]
    record('discovery', ['pdf.fill', 'editor', 'allowed'], [op?.id, op?.role, op?.permission])
    record('viewer operation', 'denied', good(await viewer.act('fetch', target)).operations?.[0]?.permission)
    const one = good(await viewer.act('fetch', { ...ask, limit: 1 }))
    record(
      'first field',
      ['f_5g0R', 'Customer', [1, 2]],
      [
        one.objects?.[0]?.id,
        one.objects?.[0]?.pdf?.field?.name,
        one.objects?.[0]?.pdf?.field?.widgets.map((item) => item.page),
      ],
    )
    if (one.next === undefined) throw Error('Missing field continuation')
    record(
      'next field',
      'Priority',
      good(await viewer.act('fetch', { ...ask, after: one.next })).objects?.[0]?.pdf?.field?.name,
    )
    denied('viewer', 'not_allowed', await viewer.act('edit', { ...(await based(viewer)), edits: [command] }))
    denied('tenant', 'not_found', await outsider.act('fetch', ask))
    const change = async (fieldId: string, value: string | boolean) =>
      editor.act('edit', { ...(await based(editor)), edits: [{ ...command, fieldId, value }] })
    denied('missing', 'deleted', await change('f_100g0R', 'Unknown'))
    denied('readonly', 'not_allowed', await change('f_9g0R', 'Override'))
    denied('length', 'invalid', await change(command.fieldId, 'x'.repeat(31)))
    denied('type', 'invalid', await change(command.fieldId, true))
    denied(
      'mixed refusal',
      'invalid',
      await editor.act('edit', {
        ...(await based(editor)),
        edits: [command, { ...command, fieldId: 'f_8g0R', value: 'Unknown' }],
      }),
    )
    const prior = ['Original', 'Medium', 'Final'],
      result = ['After', 'High', 'Final']
    record('rollback', prior, await values(editor))
    const stale = await based(peer)
    const request = { ...(await based(editor)), edits: [command, { ...command, fieldId: 'f_8g0R', value: 'High' }] }
    const ready = good(editor.prepare('edit', request))
    const assigned = good(await ready.send())
    const again = good(await ready.send())
    record('retry', true, idIn(assigned, 'change') === idIn(again, 'change'))
    denied('stale', 'changed_since', await peer.act('edit', { ...stale, edits: [{ ...command, value: 'Lost' }] }))
    record('viewer values', result, await values(viewer))
    const saved = await download(editor, 'pdf')
    const fields = good(openPdf(saved)).fields()
    record(
      'reopened',
      result,
      fields.map((item) => item.value),
    )
    record(
      'widgets',
      [1, 2],
      fields[0]?.widgets.map((item) => item.page),
    )
    record('appearance count', 2, saved.toString('latin1').split('(After) Tj').length - 1)
    record('original preserved', true, (await download(editor, 'original')).equals(bytes))
    const undo = good(await editor.act('undo', { of: [idIn(assigned, 'change')], changeId: next() }))
    record('undo', prior, await values(editor))
    good(await editor.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
    record('redo', result, await values(editor))
    record('restart', result, await values(await restart()))
  })
}
it('L09 fills a repeated PDF widget through the installed client and reopens the exported answers [cap:PD-36] [cap:CMD-PDF-FILL]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(['After', 'High', 'Final'])
}, 180000)
it('L09 compares PDF form discovery permissions atomic changes and undo over HTTP and MCP [cap:PD-36] [cap:CMD-PDF-FILL]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 240000)
