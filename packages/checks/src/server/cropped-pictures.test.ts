import { expect, it } from 'vitest'
import { given, importCopy, openFiles, sent } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn } from './test-office.ts'

it('D10 A07 T16 replaces a cropped picture once through two agent transports and retains the imported copy [cap:SL-19] [cap:CMD-DECK-REPLACE-PICTURE]', async () => {
  const { acme, boss, origin, office, mia, close } = await openFiles()
  try {
    const agent = await agentOf(boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const viewer = overMcp(await agentOf(await joins(office, acme, 'reader', 'viewer')), origin)
    const stranger = overHttp(await agentOf((await company(office, 'other')).boss), origin).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Pictures', in: acme.shared }))
    const picture = 'Slide 1/Photo'
    const detail = { id, what: 'capabilities', place: 'replacePicture' }
    for (const client of [http, mcp]) {
      expect(await client.do('fetch', detail)).toMatchObject({
        operations: [{ name: 'replacePicture', permission: 'allowed' }],
      })
    }
    expect(await viewer.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'denied' }] })
    const wide = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
      'base64',
    )
    const square = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
      'base64',
    )
    const first = await sent(http, 'red.png', wide)
    const next = await sent(mcp, 'black.png', square)
    const crop = { left: 0.25, right: 0.125, top: 0.125, bottom: 0.375 }
    await http.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addPicture',
        at: 'Slide 1',
        name: 'Photo',
        upload: first,
        description: 'First',
        position: { x: 40, y: 20, width: 160 },
      },
      { edit: 'cropPicture', picture, ...crop },
    ])
    const read = { id, what: 'object', place: picture }
    const before = { text: 'First', picture: { crop, frame: { x: 80, y: 30, width: 100, height: 40 } } }
    const after = { text: 'Second', picture: { crop, frame: { x: 105, y: 30, width: 50, height: 40 } } }
    const replacement = { edit: 'replacePicture', picture, upload: next, description: 'Second' }
    const reply = await mcp.send('fetch', read)
    expect(reply).toMatchObject({ objects: [before] })
    const seen = good(reply)
    expect(await viewer.tryEdit(id, [replacement])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(await http.tryEdit(id, [{ ...replacement, upload: '' }])).toHaveProperty('refused', 'invalid')
    expect(await mcp.tryEdit(id, [{ ...replacement, upload: 'up_missing' }])).toHaveProperty('refused', 'invalid')
    expect(await http.do('fetch', read)).toMatchObject({ revision: numberIn(seen), objects: [before] })
    const request = {
      id,
      changeId: mcp.changeId(),
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      edits: [replacement],
    }
    const [changed, replayed] = await Promise.all([mcp.do('edit', request), http.do('edit', request)])
    const change = idIn(changed, 'change')
    expect(replayed).toMatchObject({ change, revision: numberIn(seen) + 1 })
    expect(await http.do('fetch', read)).toMatchObject({ objects: [after], revision: numberIn(seen) + 1 })
    expect(await mcp.read(id, { place: picture })).toMatchObject({ text: [after] })
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [change] })
    expect(await mcp.do('fetch', read)).toMatchObject({ objects: [before] })
    expect(await http.do('fetch', { ...read, id: copy })).toMatchObject({ objects: [after] })
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    const prior = await http.do('fetch', read)
    expect(prior).toMatchObject({ objects: [after] })
    await mia.edit(id, [{ edit: 'cropPicture', picture, left: 0.125 }])
    expect(
      await mcp.send('edit', {
        ...request,
        request: idIn(prior, 'request'),
        seen: [idIn(prior, 'seen')],
        changeId: http.changeId(),
        baseRevision: numberIn(prior),
      }),
    ).toHaveProperty('refused', 'changed_since')
    expect(await http.do('fetch', read)).toMatchObject({
      objects: [{ text: 'Second', picture: { crop: { ...crop, left: 0.125 } } }],
    })
  } finally {
    await close()
  }
}, 120000)
