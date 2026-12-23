import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, importCopy, openFiles, sent } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from './test-office.ts'

it('D10 A07 T16 discovers vector inputs and replays one authenticated SVG replacement across HTTP and MCP [cap:SL-20] [cap:CMD-DECK-ADD-PICTURE] [cap:CMD-DECK-REPLACE-PICTURE]', async () => {
  const { acme, boss, origin, office, mia, close } = await openFiles()
  try {
    const agent = await agentOf(boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const viewer = overMcp(await agentOf(await joins(office, acme, 'reader', 'viewer')), origin)
    const other = overHttp(await agentOf((await company(office, 'other')).boss), origin).caller
    const id = idIn(await http.do('create', { type: 'deck', title: 'Art', in: acme.shared }))
    for (const place of ['addPicture', 'replacePicture']) {
      const ask = { id, what: 'capabilities', place }
      for (const client of [http, mcp]) {
        const details = await client.do('fetch', ask)
        expect(details).toMatchObject({ operations: [{ name: place, permission: 'allowed' }] })
        expect(JSON.stringify(details)).toContain('svg')
      }
      expect(await viewer.do('fetch', ask)).toMatchObject({ operations: [{ name: place, permission: 'denied' }] })
    }
    const upload = await sent(
      http,
      'red.png',
      Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR42mP4z8AARwzIHABvqgf5aN2vpwAAAABJRU5ErkJggg==',
        'base64',
      ),
    )
    const shape = Buffer.from(
      '<svg xmlns="http://www.w3.org/2000/svg" width="64" height="32"><rect width="64" height="32" fill="red"/></svg>',
    )
    const svg = await sent(mcp, 'red.svg', shape)
    const invalid = await sent(
      http,
      'unavailable.svg',
      Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="64" height="32"><image href="#linked"/></svg>'),
    )
    const add = { edit: 'addPicture', at: 'Slide 1', name: 'Banner', description: 'Red', upload, svg }
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }, add])
    const picture = 'Slide 1/Banner',
      inspect = { id, what: 'object', place: picture }
    const expected = (rendition: string) => ({
      objects: [{ picture: { rendition, frame: { width: 48, height: 24 } } }],
    })
    expect(await mcp.do('fetch', inspect)).toMatchObject(expected('svg'))
    const replace = { edit: 'replacePicture', picture, upload }
    await mcp.edit(id, [replace])
    const seen = await http.do('fetch', inspect)
    expect(seen).toMatchObject(expected('bitmap'))
    expect(await viewer.tryEdit(id, [{ ...replace, svg }])).toHaveProperty('refused', 'not_allowed')
    expect(await other.send('fetch', inspect)).toHaveProperty('refused', 'not_found')
    for (const wrong of [invalid, 'up_missing', upload]) {
      expect(await mcp.tryEdit(id, [{ ...replace, svg: wrong }])).toHaveProperty('refused', 'invalid')
    }
    expect(await http.do('fetch', inspect)).toMatchObject({ ...expected('bitmap'), revision: numberIn(seen) })
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      changeId: http.changeId(),
      baseRevision: numberIn(seen),
      edits: [{ ...replace, svg }],
    }
    const [change, again] = await Promise.all([http.do('edit', request), mcp.do('edit', request)])
    expect(again).toMatchObject({ change: idIn(change, 'change'), revision: numberIn(seen) + 1 })
    const deck = await given(http, id),
      pack = OfficePackage.open(deck)
    expect(pack.paths.filter((path) => pack.contentType(path) === 'image/svg+xml')).toHaveLength(1)
    const copy = await importCopy(boss, id, 'pptx', deck, acme.shared)
    const undo = await mcp.do('undo', { of: [idIn(change, 'change')] })
    expect(await http.do('fetch', inspect)).toMatchObject(expected('bitmap'))
    expect(await mcp.do('fetch', { ...inspect, id: copy })).toMatchObject(expected('svg'))
    await http.do('undo', { of: [idIn(undo, 'change')] })
    const prior = await mcp.do('fetch', inspect)
    expect(prior).toMatchObject(expected('svg'))
    await mia.edit(id, [{ edit: 'cropPicture', picture, left: 0.25 }])
    expect(
      await http.send('edit', {
        ...request,
        request: idIn(prior, 'request'),
        seen: [idIn(prior, 'seen')],
        baseRevision: numberIn(prior),
        changeId: http.changeId(),
        edits: [replace],
      }),
    ).toHaveProperty('refused', 'changed_since')
    expect(await mcp.read(id, { place: picture })).toMatchObject({
      text: [{ picture: { rendition: 'svg', crop: { left: 0.25 } } }],
    })
  } finally {
    await close()
  }
}, 120000)
