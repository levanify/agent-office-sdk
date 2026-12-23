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
  const answers = async (type: string, ending: Parameters<typeof importCopy>[2], says: string): Promise<void> => {
    const { boss, acme } = files,
      made = idIn(await boss.do('create', { type, title: 'Made', in: acme.shared })),
      bytes = await given(boss, made),
      copy = await importCopy(boss, made, ending, bytes, acme.shared)
    expect((await boss.do('download', { id: copy, format: 'original' }))['notes']).toEqual([says])
    expect(await given(boss, copy, { format: 'original' })).toEqual(bytes)
  }
  it(
    'F11 speaks of saved results for a spreadsheet [cap:ACTION-DOWNLOAD]',
    () => answers('spreadsheet', 'xlsx', `${unchanged}. ${oldResults}`),
    170_000,
  )
  it(
    'F11 does not speak of saved results for a document [cap:ACTION-DOWNLOAD]',
    () => answers('document', 'docx', unchanged),
    170_000,
  )
  it(
    'F11 does not speak of saved results for a deck [cap:ACTION-DOWNLOAD]',
    () => answers('deck', 'pptx', unchanged),
    170_000,
  )
})
