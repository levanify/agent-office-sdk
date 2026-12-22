import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { Caller, idIn, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U03 reads and renames only a selected Board label and undoes by request [cap:CHAT-INSPECT] [cap:CHAT-EDIT]', async () => {
  const list = await ownList()
  const site = await Site.open({
    boardFrames: true,
    announced: {
      ...list,
      announced: { ...list.announced, 'edit board addFrame': '2026-12-21', 'edit board renameFrame': '2026-12-21' },
    },
  })
  try {
    await site.found()
    const inputs: object[] = []
    const plans = [{ reply: 'First' }, { reply: 'Proposed', changes: [{ index: 0, value: 'Agenda' }] }]
    const address = await site.chat('', undefined, (request) => {
      const text = JSON.stringify(plans[inputs.length])
      inputs.push(request)
      return Promise.resolve(
        Response.json({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text }] }] }),
      )
    })
    const headers = { origin: address, 'content-type': 'application/json' }
    const owner = new Caller(
      site.office,
      await (await fetch(address + '/office-token', { method: 'POST', headers })).text(),
    )
    const file = idIn(await owner.do('create', { type: 'board', title: 'Private board' }))
    const frame = { edit: 'addFrame', x: 50, y: 60, width: 150, height: 90, label: 'First', clip: true }
    const revision = numberIn(await owner.edit(file, [frame, { ...frame, x: 400, label: 'Do not send' }]))
    const objects = async () =>
      z
        .array(z.object({ id: z.string(), text: z.string(), frame: z.unknown() }))
        .parse((await owner.read(file, { what: 'object' }))['objects'])
    const before = await objects()
    const first = before[0]
    if (!first) throw Error('Missing Board frame')
    const ask = async (mode: string, base = revision) => {
      const body = JSON.stringify({
        mode,
        text: mode === 'read' ? 'Read the frame' : 'Rename the frame to Agenda',
        selection: { file, place: first.id, revision: base },
      })
      const res = await fetch(address + '/chat', { method: 'POST', headers, body })
      return (await res.text())
        .trim()
        .split('\n')
        .map((line) =>
          z
            .object({
              kind: z.string(),
              text: z.string().optional(),
              request: z.string().optional(),
              type: z.string().optional(),
              place: z.string().optional(),
            })
            .parse(JSON.parse(line)),
        )
    }
    expect((await ask('read')).at(-1)).toMatchObject({ kind: 'text', text: 'First' })
    expect(await objects()).toEqual(before)
    const lines = await ask('edit')
    expect(lines.map((line) => line.kind)).toEqual(['request', 'file', 'text'])
    expect(lines[1]).toMatchObject({ type: 'board', place: first.id })
    expect(await objects()).toEqual([{ ...first, text: 'Agenda' }, ...before.slice(1)])
    expect((await ask('edit')).at(-1)?.kind).toBe('error')
    expect(inputs).toHaveLength(2)
    for (const request of inputs) {
      const sent = z.object({ input: z.array(z.object({ content: z.string() })) }).parse(request).input
      expect(z.json().parse(JSON.parse(z.string().parse(sent[0]?.content)))).toEqual([
        { index: 0, kind: 'frame', value: 'First', writable: true },
      ])
      expect(JSON.stringify(request)).not.toContain('Do not send')
      expect(JSON.stringify(request)).not.toContain('Private board')
    }
    await owner.do('undo', { of: [z.string().parse(lines[0]?.request)] })
    expect(await objects()).toEqual(before)
  } finally {
    await site.close()
  }
}, 120_000)
