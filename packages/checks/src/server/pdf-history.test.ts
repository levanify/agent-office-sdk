import { readFile } from 'node:fs/promises'
import { actions, isRefusal, type OfficeActionClient } from '@office/core'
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
const story = {
  edit: 'setTextBox',
  revision: 0,
  page: 1,
  box: { x: 12, y: 10, width: 30, height: 22 },
  size: 10,
  text: 'Alpha',
}
const insert = { edit: 'insertPage', after: '3 0 R', size: { width: 612, height: 792 }, rotation: 0 }
const original = ['3 0 R', '4 0 R']
const added = ['3 0 R', '8 0 R', '4 0 R']

function compare() {
  return pdfEdits(
    storyPdf(),
    async ({ id, editor, peer, viewer, outsider, next, record, restart, download }) => {
      const history = { id, what: 'history' } as const
      const latest = async (who: OfficeActionClient) => good(await who.act('fetch', history)).changes?.[0]
      const current = async (who: OfficeActionClient) => good(await who.act('fetch', { id, what: 'outline' }))
      const capture = async (who: OfficeActionClient) => {
        const bytes = await download(who, 'pdf')
        const pdf = good(openPdf(bytes))
        const outline = await current(who)
        return [
          outline.revision,
          outline.outline?.map((page) => page.id),
          Array.from({ length: pdf.count }, (_, index) => good(pdf.navigate({ page: index + 1, zoom: 1 })).id),
          pdf.textBoxes().map((box) => box.text),
          bytes.includes('1 0 0 rg 12 10 35 40 re f'),
        ]
      }
      const refused = (name: string, reason: string, value: unknown) =>
        record(name, reason, isRefusal(value) ? value.refused : 'accepted')
      const before = await current(editor)
      record('history original', [0, original, original, [], true], await capture(editor))
      const prior = await download(editor, 'pdf')
      refused(
        'reject mixed request',
        'invalid',
        await editor.act('edit', {
          id,
          baseRevision: before.revision,
          request: before.request,
          seen: [before.seen],
          changeId: next(),
          edits: [insert, { ...insert, rotation: 45 }],
        }),
      )
      expect((await download(editor, 'pdf')).equals(prior)).toBe(true)
      const basis = await current(editor)
      record('unchanged refusal revision', 0, basis.revision)
      const change = good(
        await editor.act('edit', {
          id,
          baseRevision: basis.revision,
          request: basis.request,
          seen: [basis.seen],
          changeId: next(),
          edits: [story, insert],
        }),
      )
      expect(change.changes?.[0]?.text).toBe('Inserted 8 0 R')
      const after = await latest(editor)
      const target = Schema.decodeUnknownSync(Schema.String)(after?.id)
      record('one history item for two edits', [1, true], [after?.revision, target === change.change])
      record('saved mixed change', [1, added, added, ['Alpha'], true], await capture(editor))
      const move = async (command: unknown) =>
        good(
          await editor.act(
            'session',
            Schema.decodeUnknownSync(actions.session.input)({ id, changeId: next(), command }),
          ),
        )
      const action = 'pdf.navigate'
      const start = await move({ action, step: 'start', revision: 1, view: { page: 1, zoom: 1 } })
      const moved = await move({ action, step: 'set', session: start.session, sequence: 1, view: { page: 3, zoom: 1 } })
      record(
        'navigate away without changing undo target',
        [3, true],
        [
          Schema.decodeUnknownSync(Schema.Struct({ page: Schema.Int }))(moved.screen).page,
          (await latest(editor))?.id === target,
        ],
      )
      refused('viewer history', 'not_allowed', await viewer.act('fetch', history))
      refused('other tenant history', 'not_found', await outsider.act('fetch', history))
      const reverse = (of: string) => ({ of: [of], changeId: next() })
      refused('viewer reversal', 'not_allowed', await viewer.act('undo', reverse(target)))
      refused('other tenant reversal', 'not_found', await outsider.act('undo', reverse(target)))
      const requests = [editor, peer].map((who) => good(who.prepare('undo', reverse(target))))
      const results = await Promise.all(requests.map((request) => request.send()))
      record(
        'one concurrent reversal',
        ['done', 'invalid'],
        results.map((value) => (isRefusal(value) ? value.refused : value.status)).sort(),
      )
      const index = results.findIndex((value) => !isRefusal(value))
      const winner = requests[index],
        result = results[index]
      if (winner === undefined || result === undefined) throw Error('Missing winning request')
      const undone = idIn(good(result), 'change')
      record('retry one reversal', true, good(await winner.send()).change === undone)
      refused('second reversal', 'invalid', await editor.act('undo', reverse(target)))
      record('restored mixed change', [2, original, original, [], true], await capture(editor))
      const again = await restart()
      record('reopened undo target', true, (await latest(again))?.id === undone)
      record('reopened original order', [2, original, original, [], true], await capture(again))
      const redo = good(again.prepare('undo', reverse(undone)))
      const done = good(await redo.send())
      record(
        'retry redo',
        [true, true],
        [good(await redo.send()).change === done.change, (await latest(again))?.id === done.change],
      )
      record('redone mixed change', [3, added, added, ['Alpha'], true], await capture(again))
      record('untouched upload', true, (await download(again, 'original')).equals(storyPdf()))
    },
    fonts,
  )
}
it('L09 reverses a grouped PDF page and story change after navigating away through the installed client [cap:PD-13]', async () => {
  expect((await compare().sdk()).at(-1)).toBe(true)
}, 120000)
it('L09 compares PDF history permissions, concurrent undo, restart and redo over HTTP and MCP [cap:PD-13]', async () => {
  expect(await compare().http()).toEqual(await compare().mcp())
}, 120000)
