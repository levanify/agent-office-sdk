import { readFile } from 'node:fs/promises'
import { notesOf, readDeck } from '@office/deck'
import { loadFonts } from '@office/draw'
import { decks, type Office } from '@office/server'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { oldFile } from '../decks/ppt-file.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { bytesAt, texts } from './reading-artifacts.ts'
import {
  agentOf,
  company,
  good,
  idIn,
  makePlace,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

let place: Place, office: Office, acme: Company, http: Caller, mcp: Caller
beforeAll(async () => {
  place = await makePlace()
  const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url))),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 }),
    origin = `http://127.0.0.1:${port}`
  await first.close()
  office = openOffice(place, { types: [decks(fonts)], origin })
  await office.listen({ port })
  acme = await company(office, 'acme')
  const auth = await agentOf(acme.boss)
  http = overHttp(auth, origin).caller
  mcp = overMcp(auth, origin)
}, 60_000)
afterAll(async () => {
  await office.close()
  await place.drop()
})
const upload = async (name: string, bytes: Uint8Array): Promise<string> => {
  const sent = await http.do('upload', { name, size: bytes.length })
  await fetch(idIn(sent, 'url'), {
    method: 'PUT',
    body: new Uint8Array(bytes),
    headers: { 'content-type': 'application/octet-stream' },
  })
  return idIn(sent, 'uploadId')
}
const title = (words: string) =>
  ({ kind: 1, place: [288, 173, 5_472, 893], placeholder: 0x0f, text: { type: 6, words } }) as const

it('F01 takes a PPT file through HTTP, edits it through MCP and gives it back as PPTX [cap:SL-55]', async () => {
  const from = await upload(
      'Plan 2001.ppt',
      oldFile({
        master: [
          { kind: 1, place: [288, 173, 5_472, 893], placeholder: 0x03, text: { type: 6, words: 'Click to edit' } },
        ],
        slides: [{ boxes: [title('Plan for 2001')], notes: 'Greet them' }, { boxes: [title('Costs')] }],
      }),
    ),
    made = await http.send('create', {
      type: 'deck',
      title: 'Plan 2001',
      from,
      in: acme.shared,
      changeId: http.changeId(),
    })
  expect(made).not.toHaveProperty('refused')
  const id = idIn(good(made))
  expect(JSON.stringify(made)).toContain('was turned into a new deck')
  expect(await texts(mcp, id)).toEqual(['Plan for 2001', 'Greet them', 'Costs'])
  await mcp.edit(id, [{ edit: 'setText', at: 'Slide 2/Title 1', text: 'Lower costs' }])
  const { deck } = readDeck(await bytesAt(await http.do('download', { id, format: 'office' })))
  expect(await texts(http, id)).toEqual(['Plan for 2001', 'Greet them', 'Lower costs'])
  expect(deck.slides.map((slide) => notesOf(deck, slide.path))).toEqual(['Greet them', ''])
})
it('F04 refuses a locked PPT file with the reason, and makes no deck of it [cap:SL-55]', async () => {
  const from = await upload('Locked.ppt', oldFile({ slides: [{ boxes: [] }], password: true }))
  expect(
    await http.send('create', { type: 'deck', title: 'Locked', from, in: acme.shared, changeId: http.changeId() }),
  ).toMatchObject({
    refused: 'invalid',
    message: saying('password'),
  })
})
