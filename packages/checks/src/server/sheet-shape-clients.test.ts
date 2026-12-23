import { unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { overHttpAndMcp, throughInstalledClient, type Feature } from './sheet-lifecycle.ts'

const shapes: Feature = {
  id: 'SH-15',
  discovers: 'spreadsheet.addShape',
  given: [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Steps']] }],
  change: [
    { edit: 'addShape', kind: 'rect', at: 'Sheet1!B2', name: 'Start', text: 'Open', width: 80, height: 36 },
    { edit: 'addShape', kind: 'ellipse', at: 'Sheet1!H7', name: 'Finish', text: 'Shipped' },
    { edit: 'addShape', kind: 'connector', name: 'Next', from: 'Sheet1!Start', to: 'Sheet1!Finish' },
    { edit: 'placeOnSheet', shape: 'Sheet1!Finish', at: 'Sheet1!K12' },
  ],
  read: async ({ office }) => {
    const xml = new TextDecoder().decode(unpackFiles(await office()).get('xl/drawings/drawing1.xml')),
      parts = xml.split(/<xdr:(?:oneCell|twoCell|absolute)Anchor/).slice(1),
      named = (part: string) => /<xdr:cNvPr\b[^>]*\bname="([^"]*)"/.exec(part)?.[1],
      idOf = (part: string) => /<xdr:cNvPr\b[^>]*\bid="([0-9]+)"/.exec(part)?.[1],
      byId = new Map(parts.map((part) => [idOf(part), named(part)]))
    return parts.map((part) => ({
      name: named(part),
      text: [...part.matchAll(/<a:t>([^<]*)</g)].map(([, words]) => words).join(''),
      at: [/<xdr:col>([0-9]+)</.exec(part)?.[1], /<xdr:row>([0-9]+)</.exec(part)?.[1]],
      joins: ['stCxn', 'endCxn'].flatMap((end) => {
        const id = new RegExp(`<a:${end} id="([0-9]+)"`).exec(part)?.[1]
        return id === undefined ? [] : [byId.get(id)]
      }),
    }))
  },
  before: [],
  after: [
    { name: 'Start', text: 'Open', at: ['1', '1'], joins: [] },
    { name: 'Finish', text: 'Shipped', at: ['10', '11'], joins: [] },
    { name: 'Next', text: '', at: [expect.any(String), expect.any(String)], joins: ['Start', 'Finish'] },
  ],
  refused: [
    {
      why: 'a line to a shape that is not there',
      edits: [{ edit: 'addShape', kind: 'connector', from: 'Sheet1!Start', to: 'Sheet1!Nobody' }],
      says: 'invalid',
    },
    {
      why: 'a name that is taken',
      edits: [
        { edit: 'addShape', kind: 'rect', at: 'Sheet1!B2', name: 'Same' },
        { edit: 'addShape', kind: 'rect', at: 'Sheet1!D2', name: 'Same' },
      ],
      says: 'exists',
    },
  ],
}
const features = [shapes]

it('A11 S28 connects two shapes and moves one through the installed client [cap:SH-15]', async () => {
  expect(await throughInstalledClient(async () => features)).toBe(
    features.reduce((rows, f) => rows + 11 + f.refused.length, 0),
  )
}, 300_000)

it('A11 S28 gives the same connected shapes over HTTP and MCP [cap:SH-15]', async () => {
  expect(await overHttpAndMcp(async () => features)).toBe(features.reduce((rows, f) => rows + 11 + f.refused.length, 0))
}, 300_000)
