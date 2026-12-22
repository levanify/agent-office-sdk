import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (agent: Caller, origin: string) => OfficeActionClient
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, origin } = files
    const agent = await agentOf(boss)
    const client = connect(agent, origin)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Photo', in: files.acme.shared }))
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly actual: unknown
      readonly expected: unknown
    }[] = []
    function record(operation: string, expected: unknown, actual: unknown) {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const bytes = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
      'base64',
    )
    const transfer = good(
      await client.act('upload', { name: 'Proof.png', size: bytes.length, changeId: agent.changeId() }),
    )
    const sent = await fetch(idIn(transfer, 'url'), {
      method: 'PUT',
      body: bytes,
      headers: { 'content-type': 'application/octet-stream' },
    })
    expect(sent.ok).toBe(true)
    const upload = idIn(transfer, 'uploadId')
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'North sales increased' }] }])
    const info = good(await client.act('fetch', { id, what: 'capabilities', place: 'document.setPosition' }))
      .operations?.[0]
    const schema = JSON.stringify(info?.schema ?? {})
    record(
      'discover wrap',
      ['allowed', true, true, true],
      [info?.permission, schema.includes('"square"'), schema.includes('"topBottom"'), schema.includes('"inline"')],
    )
    const read = async (place: string, who = client) => good(await who.act('fetch', { id, what: 'object', place }))
    const picture = 'picture 1'
    const original = (await read('paragraph 1')).objects?.[0]?.id
    if (original === undefined) throw Error('Missing paragraph')
    const observe = async (who = client) => {
      const result = await read(picture, who)
      const item = result.objects?.find((value) => value.kind === 'picture')
      if (item === undefined || item.documentPicture === undefined) throw Error('Missing picture geometry')
      const { width, height, rotation, wrap, paragraph, crop } = item.documentPicture
      return [result.revision, paragraph === original, width, height, rotation, crop.left, wrap, item.text]
    }
    const command = async (
      place: string,
      edits: readonly (Readonly<Record<string, unknown>> & { readonly edit: string })[],
    ) => {
      const base = await read(place)
      return {
        id,
        exactRevision: true,
        baseRevision: base.revision,
        request: base.request,
        seen: [base.seen],
        changeId: agent.changeId(),
        edits: [...edits],
      }
    }
    const place = {
      edit: 'addPicture',
      where: { in: 'paragraph 1', behind: 'North' },
      upload,
      description: 'Sales mark',
      width: 100,
      height: 50,
    }
    const insert = good(client.prepare('edit', await command('paragraph 1', [place])))
    const first = good(await insert.send()),
      again = good(await insert.send())
    if (first.change === undefined) throw Error('Missing picture change')
    record('retry picture', [2, 2, true], [first.revision, again.revision, first.change === again.change])
    record('inline picture', [2, true, 100, 50, 0, 0, 'inline', 'Sales mark'], await observe())
    const position = (wrap: string) => ({ edit: 'setPosition', shapes: [picture], wrap })
    const stale = await command(picture, [position('behind')])
    const wrapped = good(
      await client.act(
        'edit',
        await command(picture, [
          { edit: 'setPosition', shapes: [picture], width: 120 },
          { edit: 'cropPicture', picture, left: 0.25 },
          { ...position('square'), rotation: 45 },
        ]),
      ),
    )
    if (wrapped.change === undefined) throw Error('No wrapped change')
    const square = [3, true, 90, 60, 45, 0.25, 'square', 'Sales mark']
    record('cropped square', square, await observe())
    const reject = async (operation: string, reason: string, payload: typeof stale, who = client) => {
      const reply = await who.act('edit', payload)
      record(operation, reason, isRefusal(reply) ? reply.refused : 'accepted')
    }
    await reject('reject stale', 'changed_since', stale)
    await reject(
      'reject offsets',
      'invalid',
      await command(picture, [position('behind'), { ...position('front'), x: 25 }]),
    )
    record('rollback square', square, await observe())
    const person = await agentOf(await joins(files.office, files.acme, 'reader', 'viewer'))
    const viewer = connect(person, origin)
    const basis = await read(picture, viewer)
    record('viewer geometry', [3, true, 90, 60, 45, 0, 'square', 'Sales mark'], await observe(viewer))
    await reject(
      'deny viewer write',
      'not_allowed',
      {
        ...(await command(picture, [position('front')])),
        request: basis.request,
        seen: [basis.seen],
        changeId: person.changeId(),
      },
      viewer,
    )
    good(await client.act('undo', { of: [wrapped.change], changeId: agent.changeId() }))
    record('undo wrapping', [4, true, 100, 50, 0, 0, 'inline', 'Sales mark'], await observe())
    const outsider = connect(await agentOf((await company(files.office, 'outside')).boss), origin)
    const denied = await outsider.act('fetch', { id, what: 'object', place: picture })
    if (!isRefusal(denied)) throw Error('Foreign picture disclosed')
    expect(denied.message).not.toMatch(/Sales|North/)
    record('deny unrelated read', 'not_found', denied.refused)
    process.stdout.write('PICTURE_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 T13 anchors and crops an image through the installed client [cap:DO-37] [cap:DO-38]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', connect)).toHaveLength(11)
  })
}, 120_000)
it('W01 compares picture geometry and wrap permissions on HTTP and MCP [cap:DO-37] [cap:DO-38]', async () => {
  const http = await compare('http', (agent, origin) => {
    const caller = overHttp(agent, origin).caller
    return actionClient((name, body) => caller.send(name, body))
  })
  const mcp = await compare('mcp', (agent, origin) => {
    const caller = overMcp(agent, origin)
    return actionClient((name, body) => caller.send(name, body))
  })
  expect(http).toEqual(mcp)
}, 120_000)
