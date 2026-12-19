import { expect, it } from 'vitest'
import { everyEditOf, look, takesBack } from './every-edit-among-people.ts'
import { openPeople } from './trying-among-people.ts'

it('A06 looks again', async () => {
  const people = await openPeople(), { mia, boss, files } = people, every = await everyEditOf(files, 'spreadsheet', people.cole), said: string[] = []
  const trial = every.trials.find((t) => t.edit.edit === 'confirmResults')
  if (trial === undefined) throw new Error('none')
  for (const how of ['only set', 'set and yes', 'set and yes', 'only set']) {
    const { id, edit, done } = await every.ready(trial), cells = async () => JSON.stringify(await boss.do('fetch', { id, what: 'content', place: 'Sheet1!A1:E4' })).slice(0, 900)
    said.push(how, await cells())
    const yes = await every.ask(mia, id, await look(mia, id), edit)
    said.push(yes.says)
    if (yes.is === 'done') said.push(String(await takesBack(how === 'only set' ? boss : mia, [yes.change])))
    said.push(String(await takesBack(boss, done)), await cells())
  }
  await files.close()
  expect(said).toEqual([])
}, 900_000)
