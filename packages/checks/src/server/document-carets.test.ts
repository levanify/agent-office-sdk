import type { Office } from '@office/server'
import { expect, it } from 'vitest'
import { writtenTogether } from '../documents/written-together.ts'
import { openFiles } from './changed-in-office.ts'
import { goesLive } from './live-person.ts'
import { numberIn, type Caller } from './test-office.ts'

const caretOf = async (office: Office, watcher: Caller, id: string, name: string): Promise<string | undefined> => {
  const looking = goesLive(office, watcher, id, 0)
  try {
    return (await looking.next('welcome')).people.find((p) => p.name.startsWith(name))?.place
  } finally {
    looking.leave()
  }
}
it('E05 E01 keeps the caret of another editor beside its word through insertions, a split and a deletion [cap:DO-57]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme } = files,
      id = await writtenTogether(boss, acme.shared),
      revision = numberIn(await boss.read(id)),
      one = goesLive(office, boss, id, revision),
      two = goesLive(office, mia, id, revision)
    try {
      await one.next('welcome')
      await two.next('welcome')
      await boss.edit(id, [{ edit: 'setText', at: 'paragraph 2', text: 'Bravo charlie echo' }])
      const [home] = (await one.next('changed')).change.recorded.touched.flatMap((t) =>
        'writes' in t ? [t.writes] : [],
      )
      two.say({ kind: 'here', place: `${home ?? ''}/at_6` })
      const start = await caretOf(office, boss, id, 'mia')
      expect(start).toBe(`${home ?? ''}/at_6`)
      await boss.edit(id, [
        { edit: 'insertBlocks', where: { before: 'paragraph 1' }, blocks: [{ paragraph: 'First' }] },
      ])
      await boss.edit(id, [{ edit: 'replaceText', find: 'Bravo', replacement: 'Before bravo' }])
      const typed = await caretOf(office, boss, id, 'mia')
      expect(typed).toBe(`${home ?? ''}/at_13`)
      await boss.edit(id, [{ edit: 'splitParagraph', at: 'paragraph 3', offset: 13 }])
      const split = await caretOf(office, boss, id, 'mia')
      expect(split).toMatch(/\/at_0$/)
      expect(split).not.toContain(home)
      await boss.edit(id, [{ edit: 'replaceText', find: 'charlie echo', replacement: 'my charlie echo' }])
      await boss.edit(id, [{ edit: 'deleteBlocks', blocks: ['paragraph 4'] }])
      expect(await caretOf(office, boss, id, 'mia')).toBeUndefined()
    } finally {
      one.leave()
      two.leave()
    }
  } finally {
    await files.close()
  }
}, 120_000)
