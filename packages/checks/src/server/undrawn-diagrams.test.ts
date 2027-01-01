import { Schema } from 'effect'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { OfficePackage, textOfBytes } from '@office/ooxml'
import { bytesAt, sends, sharesWith } from '../access/marked-files.ts'
import { changedFile } from '../decks/try-deck.ts'
import { diagrams, undrawn } from '../decks/undrawn-diagrams.ts'
import { signedFile } from '../documents/signed-file.ts'
import { openFiles, type Files } from './changed-in-office.ts'
import { whomOf, idIn, joins, listIn } from './test-office.ts'

const note =
    'A diagram on slide 1 has no stored picture. The text of all its items is in this copy, also of items that PowerPoint may not show',
  unsigned = 'The file is digitally signed, but this copy is not'
let files: Files
beforeAll(async () => {
  files = await openFiles()
}, 90_000)
afterAll(async () => {
  await files.close()
})

it('D08 tells a viewer who downloads a deck what the copy says beyond the app, also when the file was signed [cap:SL-26]', async () => {
  const { boss, office, acme } = files,
    vic = await joins(office, acme, 'vic'),
    plain = changedFile(diagrams(1), undrawn)
  for (const [bytes, said] of [
    [plain, [note]],
    [signedFile(plain), [unsigned, note]],
  ] as const) {
    const from = await sends(boss, 'Team.pptx', bytes),
      id = idIn(await boss.do('create', { type: 'deck', title: 'Team', asNew: true, from }))
    await sharesWith(boss, id, whomOf(acme, 'vic'), 'viewer')
    const copy = await vic.do('download', { id, format: 'office' })
    expect(listIn(copy, 'notes', Schema.String)).toEqual(said)
    const words = [...OfficePackage.entries(await bytesAt(copy))]
      .filter(([path]) => path.startsWith('ppt/diagrams/data'))
      .map(([, part]) => textOfBytes(part))
      .join('')
    expect(words).toContain('Board')
    expect(words).toContain('West')
  }
}, 90_000)
