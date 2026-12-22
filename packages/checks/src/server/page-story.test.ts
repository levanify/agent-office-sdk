import { storyPdf } from './story-pdf.cases.ts'
import { openPdf, pdfSearch } from '@office/pdf'
import { expect, it } from 'vitest'
import { pdfEdits } from './pdf-edits.ts'
import { pageStory } from './page-story.cases.ts'
import { good, idIn } from './test-office.ts'

function compare() {
  const bytes = pageStory(storyPdf())
  return pdfEdits(bytes, async ({ id, viewer, editor, record, next, download, restart }) => {
    const ask = { id, what: 'object', place: 'pdf.pages' } as const
    const first = good(await editor.act('fetch', ask))
    const query = { id, ...good(pdfSearch({ query: 'Alpha', pageRange: { first: 1, last: 1 } })) }
    const unturned = [12, 10, 18, 10, 18, 20, 12, 20]
    const turned = [90, 12, 90, 18, 80, 18, 80, 12]
    const search = async () => good(await viewer.act('fetch', query)).objects?.[0]?.pdf?.match?.quads[0]
    record('before rotation', unturned, await search())
    const command = good(
      editor.prepare('edit', {
        id,
        baseRevision: first.revision,
        exactRevision: true,
        request: first.request,
        seen: [first.seen],
        changeId: next(),
        edits: [{ edit: 'rotatePages', ids: ['3 0 R'], angle: 90 }],
      }),
    )
    const change = idIn(good(await command.send()), 'change')
    record('rotation retry', true, idIn(good(await command.send()), 'change') === change)
    record('rotated words', turned, await search())
    const reader = good(openPdf(await download(editor, 'pdf')))
    record('exported story', good(openPdf(bytes)).textBoxes(), reader.textBoxes())
    record('exported words', turned, good(reader.search({ query: 'Alpha' }))[0]?.quads[0])
    record('original', true, (await download(editor, 'original')).equals(bytes))
    const undo = good(await editor.act('undo', { of: [change], changeId: next() }))
    record('restored words', unturned, await search())
    good(await editor.act('undo', { of: [idIn(undo, 'change')], changeId: next() }))
    record('replayed words', turned, await search())
    const again = await restart()
    const stored = good(await again.act('fetch', query))
    record('stored words', turned, stored.objects?.[0]?.pdf?.match?.quads[0])
  })
}
it('L09 locates editable words after PDF page rotation and restart through the installed client [cap:PD-22] [cap:CMD-PDF-ROTATE-PAGES]', async () => {
  expect(await compare().sdk()).toHaveLength(9)
}, 180_000)
it('L09 compares editable PDF page rotation with search and export on HTTP and MCP [cap:PD-22] [cap:CMD-PDF-ROTATE-PAGES]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 240_000)
