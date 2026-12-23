import { unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { sent } from './changed-in-office.ts'
import { overHttpAndMcp, throughInstalledClient, type Feature } from './sheet-lifecycle.ts'

const logo = new Uint8Array(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR4nGO4ISICRwzIHABuOggBlggyWgAAAABJRU5ErkJggg==',
    'base64',
  ),
)
const pictureOf = (upload: string): Feature => {
  const picture = { edit: 'addPicture', upload, inCell: true } as const,
    { inCell: _, ...floating } = picture
  return {
    id: 'SH-14',
    discovers: 'spreadsheet.addPicture',
    given: [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Name', 'Photo'],
          ['Pear', null],
          ['Apple', null],
        ],
      },
    ],
    change: [
      { ...picture, at: 'Sheet1!B2', description: 'A pear' },
      { ...floating, at: 'Sheet1!D2', description: 'Company logo', name: 'Logo' },
      { edit: 'sort', range: 'Sheet1!A1:B3', by: [{ column: 'Name' }] },
    ],
    read: async ({ cells, outline, office }) => ({
      cells: (await cells('Sheet1!A2:B3')).map((row) => row.map((cell) => cell.picture ?? cell.value ?? null)),
      floats: JSON.stringify(await outline()).includes('"title":"Picture Logo'),
      files: [...unpackFiles(await office())].filter(([path]) => path.startsWith('xl/media/')).length,
    }),
    before: {
      cells: [
        ['Pear', null],
        ['Apple', null],
      ],
      floats: false,
      files: 0,
    },
    after: {
      cells: [
        ['Apple', null],
        ['Pear', { description: 'A pear' }],
      ],
      floats: true,
      files: 2,
    },
    refused: [
      {
        why: 'a size for a picture in a cell',
        edits: [{ ...picture, at: 'Sheet1!B2', description: '', width: 40 }],
        says: 'invalid',
      },
      {
        why: 'an upload that never arrived',
        edits: [{ ...picture, at: 'Sheet1!B2', description: '', upload: 'up_missing' }],
        says: 'invalid',
      },
    ],
  }
}
const rows = 13

it('A11 S28 sorts a picture with its cell and leaves a floating one through the installed client [cap:SH-14]', async () => {
  expect(await throughInstalledClient(async ({ mia }) => [pictureOf(await sent(mia, 'Pear.png', logo))])).toBe(rows)
}, 300_000)

it('A11 S28 gives the same pictures over HTTP and MCP [cap:SH-14]', async () => {
  expect(await overHttpAndMcp(async ({ mia }) => [pictureOf(await sent(mia, 'Pear.png', logo))])).toBe(rows)
}, 300_000)
