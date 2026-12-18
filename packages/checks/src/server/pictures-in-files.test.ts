import { deflateSync } from 'node:zlib'
import { unpackFiles } from '@office/ooxml'
import { fileWorkers, joinedTypes, type Office, type Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { agentOf, company, good, idIn, joins, makePlace, numberIn, openOffice, saying, type Caller, type Company, type Place } from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), side = 40
const part = (name: string, body: Uint8Array): Buffer => {
  const named = Buffer.concat([Buffer.from(name, 'latin1'), body]), length = Buffer.alloc(4), sum = Buffer.alloc(4)
  length.writeUInt32BE(body.length)
  sum.writeUInt32BE(crc(named))
  return Buffer.concat([length, named, sum])
}
function crc(bytes: Uint8Array): number {
  let sum = 0xff_ff_ff_ff
  for (const byte of bytes) { sum ^= byte; for (let bit = 0; bit < 8; bit++) sum = sum >>> 1 ^ ((sum & 1) === 1 ? 0xed_b8_83_20 : 0) }
  return (sum ^ 0xff_ff_ff_ff) >>> 0
}
function square(shade: number): Uint8Array {
  const head = Buffer.alloc(13)
  head.writeUInt32BE(side, 0)
  head.writeUInt32BE(side, 4)
  head.set([8, 2, 0, 0, 0], 8)
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), part('IHDR', head), part('IDAT', deflateSync(Buffer.alloc(side * (side * 3 + 1), shade))), part('IEND', Buffer.alloc(0))])
}
describe('pictures that are sent and put into a file', () => {
  let place: Place, office: Office, acme: Company, ben: Caller
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place), { port } = await first.listen({ port: 0 }), report = (error: unknown): void => { process.stderr.write(`${String(error)}\n`) }
    await first.close()
    office = openOffice(place, { origin: `http://127.0.0.1:${port}`, report, types: await joinedTypes(fontFolder), workshop: fileWorkers(fontFolder, report, { workers: 1 }) })
    await office.listen({ port })
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben')
  }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })

  const asks = async (who: Caller, bytes: Uint8Array): Promise<Reply> => who.do('upload', { name: 'logo.png', size: bytes.length })
  const sends = async (who: Caller, bytes: Uint8Array): Promise<string> => {
    const sent = await asks(who, bytes)
    await fetch(idIn(sent, 'url'), { method: 'PUT', body: Buffer.from(bytes), headers: { 'content-type': 'application/octet-stream' } })
    return idIn(sent, 'uploadId')
  }
  const deck = async (): Promise<string> => {
    const id = idIn(await acme.boss.do('create', { type: 'deck', title: 'Pitch', in: acme.shared }))
    await acme.boss.edit(id, [{ edit: 'addSlide', layout: 'Title Only', position: 'end', title: 'One' }])
    return id
  }
  const logo = (upload: string, at = 'Slide 1') => ({ edit: 'addPicture', at, upload, description: 'The company logo', position: { x: 60, y: 60, width: 120 } })
  const picturesIn = async (who: Caller, id: string): Promise<readonly Buffer[]> => {
    const file = await who.do('download', { id, format: 'office' }), answer = await fetch(idIn(file, 'url'))
    return [...unpackFiles(new Uint8Array(await answer.arrayBuffer()))].flatMap(([path, bytes]) => (path.startsWith('ppt/media/') ? [Buffer.from(bytes)] : []))
  }

  it('D10 puts pictures that were sent into a deck, and takes them back', async () => {
    const id = await deck(), first = square(200), second = square(30)
    const done = await acme.boss.edit(id, [logo(await sends(acme.boss, first)), logo(await sends(acme.boss, second))])
    expect((await picturesIn(acme.boss, id)).map((bytes) => bytes.toString('hex')).sort()).toEqual([first, second].map((bytes) => Buffer.from(bytes).toString('hex')).sort())
    good(await acme.boss.send('undo', { of: [idIn(done, 'change')], changeId: acme.boss.changeId() }))
    expect(await picturesIn(acme.boss, id)).toEqual([])
  })
  it('D10 puts a picture into a version that somebody else has changed since, and lets an agent do it for its person', async () => {
    const id = await deck(), agent = await agentOf(acme.boss), look = await agent.read(id)
    await acme.boss.edit(id, [{ edit: 'addSlide', layout: 'Title Only', position: 'end', title: 'Two' }])
    const reply = await agent.send('edit', { id, changeId: agent.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], reliedOn: [idIn(look, 'seen')], baseRevision: numberIn(look), edits: [logo(await sends(agent, square(90)))] })
    expect(reply).toMatchObject({ status: 'done' })
    expect(await picturesIn(acme.boss, id)).toHaveLength(1)
  })
  it('W09 puts a picture into a document', async () => {
    const id = idIn(await acme.boss.do('create', { type: 'document', title: 'Report', in: acme.shared }))
    await acme.boss.edit(id, [{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Our logo' }] }])
    expect(await acme.boss.tryEdit(id, [{ edit: 'addPicture', where: { after: 'paragraph 1' }, upload: await sends(acme.boss, square(120)), description: 'The company logo' }])).toMatchObject({ status: 'done' })
  })
  it('P04 says the same of a picture that somebody else sent, that has not arrived and that never was', async () => {
    const id = await deck(), his = await sends(ben, square(10)), late = idIn(await asks(acme.boss, square(11)), 'uploadId')
    for (const upload of [his, late, 'up_nothing', 'nonsense']) expect(await acme.boss.tryEdit(id, [logo(upload)])).toMatchObject({ refused: 'invalid', message: saying(`There is no upload "${upload}"`) })
    expect(await picturesIn(acme.boss, id)).toEqual([])
  })
})
