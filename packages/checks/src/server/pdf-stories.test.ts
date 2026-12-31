import { readFile } from 'node:fs/promises'
import { isRefusal, type OfficeActionClient } from '@office/core'
import { loadFonts } from '@office/draw'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { pdfEdits } from './pdf-edits.ts'
import { storyPdf } from './story-pdf.cases.ts'
import { good, idIn } from './test-office.ts'
const fonts = await loadFonts(
  (name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)),
  ['Liberation Mono'],
)
const insert = {
  edit: 'setTextBox',
  revision: 0,
  page: 1,
  box: { x: 12, y: 10, width: 30, height: 22 },
  size: 10,
  text: 'Alpha\nBeta',
}
const storyId = 'p_3g0R'
const change = { edit: 'setTextBox', revision: 1, id: storyId, text: 'Gamma\nBeta' }
const face = { start: 1, end: 4, font: 'Courier', weight: 'bold', color: '#ff0000' }
const style = { edit: 'setTextStyle', id: storyId, revision: 2, ...face }
const move = {
  edit: 'setTextBounds',
  id: storyId,
  revision: 2,
  fit: 'wrap',
  box: { x: 20, y: 5, width: 18, height: 46 },
}
const initial = {
  box: insert.box,
  size: 10,
  text: insert.text,
  font: 'Courier',
  fit: 'strict',
  styles: [],
  lines: [
    { start: 0, baseline: 18, width: 30 },
    { start: 6, baseline: 30, width: 24 },
  ],
}
const reflow = {
  ...initial,
  box: move.box,
  text: change.text,
  fit: 'wrap',
  styles: [face],
  lines: [
    { start: 0, baseline: 13, width: 18 },
    { start: 3, baseline: 25, width: 12 },
    { start: 6, baseline: 37, width: 18 },
    { start: 9, baseline: 49, width: 6 },
  ],
}
const story = Schema.Struct({ story: Schema.Unknown })
function compare() {
  return pdfEdits(
    storyPdf(),
    async ({ id, editor, peer, viewer, outsider, next, record, restart, download }) => {
      const commands = [insert.edit, style.edit, move.edit]
      for (const name of commands) {
        const ask = { id, what: 'capabilities', place: 'pdf.' + name } as const
        const available = await editor.act('fetch', ask)
        expect(isRefusal(available)).toBe(false)
        const operation = good(available).operations?.[0]
        record(
          'story discovery ' + name,
          ['editor', 1, 'allowed', 'denied'],
          [
            operation?.role,
            operation?.version,
            operation?.permission,
            good(await viewer.act('fetch', ask)).operations?.[0]?.permission,
          ],
        )
      }
      const ask = { id, what: 'object', place: 'pdf.text 1' } as const
      const read = async (who: OfficeActionClient) => good(await who.act('fetch', ask))
      const before = await read(editor)
      const based = (reply: typeof before) => ({
        id,
        baseRevision: reply.revision,
        request: reply.request,
        seen: [reply.seen],
        changeId: next(),
      })
      const effect = (reply: typeof before) => Schema.decodeUnknownSync(story)(reply.objects?.[0]?.pdf).story
      const denied = (operation: string, expected: string, result: unknown) =>
        record(operation, expected, isRefusal(result) ? result.refused : 'accepted')
      record('blank supported', [storyId, 'textSlot'], [before.objects?.[0]?.id, before.objects?.[0]?.kind])
      record(
        'discover page stories',
        true,
        good(await viewer.act('fetch', { id, what: 'outline' })).notes?.some(
          (note) => note.includes('pdf.text 1') && commands.every((name) => note.includes(name)),
        ),
      )
      denied('other tenant', 'not_found', await outsider.act('fetch', ask))
      denied('existing artwork', 'unsupported', await editor.act('fetch', { ...ask, place: 'pdf.text 2' }))
      denied('unreadable page', 'invalid', await editor.act('fetch', { ...ask, place: 'pdf.text 3' }))
      for (const command of [insert, style, move])
        denied(
          'viewer ' + command.edit,
          'not_allowed',
          await viewer.act('edit', { ...based(await read(viewer)), edits: [command] }),
        )
      for (const [name, reason, bad] of [
        ['unsupported page', 'unsupported', { ...insert, page: 2 }],
        ['incompatible glyph', 'invalid', { ...insert, text: '日本' }],
        ['incorrect revision', 'changed_since', { ...insert, revision: 5 }],
        ['overflow', 'invalid', { ...insert, box: { ...insert.box, width: 29 } }],
      ] as const)
        denied(name, reason, await editor.act('edit', { ...based(await read(editor)), edits: [bad] }))
      const stale = await read(peer)
      const request = good(editor.prepare('edit', { ...based(await read(editor)), edits: [insert] }))
      const result = good(await request.send()),
        retry = good(await request.send())
      record('insert retry', [1, 1, true], [result.revision, retry.revision, result.change === retry.change])
      denied('stale insertion', 'changed_since', await peer.act('edit', { ...based(stale), edits: [insert] }))
      record('saved baselines', initial, effect(await read(viewer)))
      const first = await download(editor, 'pdf')
      record(
        'native first story',
        true,
        first.includes('/AOBox [12 10 30 22 10]') && first.includes('(Alpha) Tj') && first.includes('/WinAnsiEncoding'),
      )
      const back = await restart()
      record('restart', initial, effect(await read(back)))
      const replace = good(await back.act('edit', { ...based(await read(back)), edits: [change] }))
      const after = await read(back)
      record('replace by ID', change.text, good(openPdf(await download(back, 'pdf'))).textBoxes()[0]?.text)
      for (const [name, reason, bad] of [
        ['unknown font', 'unsupported', { ...style, font: 'Unknown' }],
        ['style across break', 'invalid', { ...style, end: 7 }],
        ['strict clipping', 'invalid', { ...move, fit: 'strict' }],
        ['outside crop', 'invalid', { ...move, box: { ...move.box, x: 192 } }],
        ['stale style', 'changed_since', { ...style, revision: 1 }],
        ['stale bounds', 'changed_since', { ...move, revision: 1 }],
        ['missing target', 'deleted', { ...style, id: 'p_60g0R' }],
      ] as const)
        denied(name, reason, await back.act('edit', { ...based(await read(back)), edits: [style, bad] }))
      record('rollback', [{ ...initial, text: change.text }, 2], [effect(await read(back)), after.revision])
      const edit = good(back.prepare('edit', { ...based(await read(back)), edits: [style, move] }))
      const commit = good(await edit.send())
      record('mixed retry', [3, true], [commit.revision, good(await edit.send()).change === commit.change])
      const styled = await read(back)
      record('styles and lines', reflow, effect(styled))
      record(
        'substitution notices',
        [true, true],
        ['Liberation Mono', 'Liberation Mono Bold'].map((name) =>
          styled.objects?.[0]?.pdf?.warnings.some((note) => note.includes(name)),
        ),
      )
      const saved = await download(back, 'pdf')
      record('unchanged artwork', true, saved.includes('1 0 0 rg 12 10 35 40 re f'))
      record(
        'native styling',
        true,
        saved.includes('/Courier-Bold') && saved.includes('1 0 0 rg') && saved.includes('/AOWrap [1 3]'),
      )
      const reopened = good(openPdf(saved))
      record('reopened glyphs', reflow.lines, reopened.textBoxes()[0]?.lines)
      record('original unchanged', true, (await download(back, 'original')).equals(storyPdf()))
      denied(
        'protect styles',
        'unsupported',
        await back.act('edit', { ...based(await read(back)), edits: [{ ...change, text: 'Plain', revision: 3 }] }),
      )
      const undo = async (command: typeof commit) =>
        good(await back.act('undo', { of: [idIn(command, 'change')], changeId: next() }))
      const undone = await undo(commit)
      record('undo mixed', { ...initial, text: change.text }, effect(await read(back)))
      const redone = good(await back.act('undo', { of: [idIn(undone, 'change')], changeId: next() }))
      record('redo mixed', reflow, effect(await read(back)))
      good(await back.act('undo', { of: [idIn(redone, 'change')], changeId: next() }))
      await undo(replace)
      record('undo replacement', initial, effect(await read(back)))
      await undo(result)
      const removed = await download(back, 'pdf')
      record(
        'undo insertion',
        ['textSlot', false, false],
        [(await read(back)).objects?.[0]?.kind, removed.includes('/AOBox'), removed.includes('(Alpha) Tj')],
      )
    },
    fonts,
  )
}
it('L09 creates, formats and positions a PDF story through an installed client and preserves the other page [cap:PD-08] [cap:PD-09] [cap:PD-10] [cap:CMD-PDF-SET-TEXT-BOX] [cap:CMD-PDF-SET-TEXT-STYLE] [cap:CMD-PDF-SET-TEXT-BOUNDS]', async () => {
  expect((await compare().sdk()).at(-1)).toEqual(['textSlot', false, false])
}, 120000)
it('L09 compares PDF story discovery, reflow, font checks and atomic history through HTTP and MCP [cap:PD-08] [cap:PD-09] [cap:PD-10] [cap:CMD-PDF-SET-TEXT-BOX] [cap:CMD-PDF-SET-TEXT-STYLE] [cap:CMD-PDF-SET-TEXT-BOUNDS]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
