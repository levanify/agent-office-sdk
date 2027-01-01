import { Schema } from 'effect'
import { OpenArtifact, PersonId, type Guard } from '@office/core'
import { sheet } from '@office/sheet'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { changing, goesLive } from './live-person.ts'
import { headersOf, good, numberIn } from './test-office.ts'

it('P10 E01 revalidates an editor change on the live connection and acknowledges an exact retry once [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { office, mia, boss, origin, acme } = files
    const id = await sheetWith(boss, 'Browser', [[1, 2]], acme.shared)
    const person = Schema.decodeUnknownSync(PersonId)(good(await office.settings.me(mia.key)).person.id)
    const policy = { edit: 'rangePolicy', range: 'Sheet1!B1', grants: [person] }
    await boss.edit(id, [policy])
    const start = await fetch(origin + '/v1/files/' + id + '/snapshot', {
      headers: headersOf(mia.key),
    })
    expect(start.status).toBe(200)
    const file = new OpenArtifact(sheet, new Uint8Array(await start.arrayBuffer()))
    const guard: Guard = { principal: { person, role: 'editor', via: 'person', member: (id) => id === person } }
    const context = {
      ids: { next: () => 'x1' },
      author: person,
      now: '2026-12-21T10:00:00',
      linked: () => undefined,
      upload: () => undefined,
    }
    const made = file.request([{ edit: 'setCells', at: 'Sheet1!B1', values: [[21]] }], context, undefined, guard)
    if ('refusal' in made) throw Error(made.refusal.message)
    const live = goesLive(office, mia, id, 2)
    try {
      await live.next('welcome')
      const change = mia.changeId()
      live.say(changing(1, 2, made.edits, change))
      const first = await live.untilHeard((messages) =>
        messages.find((m) => m.kind === 'changed' || m.kind === 'refused'),
      )
      expect(first).toMatchObject({ kind: 'changed', yours: 1, change: { revision: 3 } })
      live.say(changing(2, 2, made.edits, change))
      expect(
        await live.untilHeard((messages) =>
          messages.find((m) => m.kind === 'refused' || (m.kind === 'changed' && m.yours === 2)),
        ),
      ).toMatchObject({ kind: 'changed', yours: 2, change: { revision: 3 } })
      expect(numberIn(await boss.read(id))).toBe(3)
    } finally {
      live.leave()
    }
    await boss.edit(id, [{ ...policy, grants: [] }])
    const back = goesLive(office, mia, id, 4)
    try {
      await back.next('welcome')
      back.say(changing(3, 4, made.edits, mia.changeId()))
      expect(
        await back.untilHeard((messages) => messages.find((m) => m.kind === 'changed' || m.kind === 'refused')),
      ).toMatchObject({ kind: 'refused', turn: 3, refused: 'not_allowed' })
      expect(await cellsIn(boss, id, 'Sheet1!B1')).toEqual([[21]])
      expect(numberIn(await boss.read(id))).toBe(4)
    } finally {
      back.leave()
    }
  } finally {
    await files.close()
  }
}, 120000)
