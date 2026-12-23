import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { given, importCopy, openFiles, type Files } from './changed-in-office.ts'
import { idIn } from './test-office.ts'

const unchanged = 'This is the file as it was uploaded, without what was changed here since',
  oldResults = 'Excel and other programs show its results as they were saved'
describe('the file as it was uploaded', () => {
  let files: Files
  beforeAll(async () => {
    files = await openFiles()
  }, 300_000)
  afterAll(async () => {
    await files.close()
  })
  const answers = async (type: string, ending: Parameters<typeof importCopy>[2]) => {
    const { boss, acme } = files,
      made = idIn(await boss.do('create', { type, title: 'Made', in: acme.shared })),
      bytes = await given(boss, made),
      copy = await importCopy(boss, made, ending, bytes, acme.shared)
    return {
      bytes,
      notes: (await boss.do('download', { id: copy, format: 'original' }))['notes'],
      original: await given(boss, copy, { format: 'original' }),
    }
  }
  it('F11 speaks of saved results for a spreadsheet [cap:ACTION-DOWNLOAD]', async () => {
    const { bytes, notes, original } = await answers('spreadsheet', 'xlsx')
    expect(notes).toEqual([`${unchanged}. ${oldResults}`])
    expect(original).toEqual(bytes)
  }, 170_000)
  it('F11 does not speak of saved results for a document [cap:ACTION-DOWNLOAD]', async () => {
    const { bytes, notes, original } = await answers('document', 'docx')
    expect(notes).toEqual([unchanged])
    expect(original).toEqual(bytes)
  }, 170_000)
  it('F11 does not speak of saved results for a deck [cap:ACTION-DOWNLOAD]', async () => {
    const { bytes, notes, original } = await answers('deck', 'pptx')
    expect(notes).toEqual([unchanged])
    expect(original).toEqual(bytes)
  }, 170_000)
})
