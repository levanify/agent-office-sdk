import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { Browser } from './browser.ts'
import { company, idIn, listIn, makePlace, numberIn, openOffice, saying } from './test-office.ts'

it('C02 returns an invalid folder refusal for a slash or duplicate name without a server error or a change [cap:WORK-H4]', async () => {
  const place = await makePlace(),
    errors: unknown[] = [],
    office = openOffice(place, {
      report: (error) => {
        errors.push(error)
      },
    })
  try {
    const browser = new Browser(`http://127.0.0.1:${(await office.listen({ port: 0 })).port}`)
    const { boss, shared } = await company(office, 'acme')
    const folder = idIn(await boss.do('create', { type: 'folder', title: 'Reports', in: shared }), 'id')
    const items = () => boss.do('fetch', { id: shared, what: 'items' })
    const previous = await items()
    for (const [name, reason] of [
      ['Two/Parts', 'slash'],
      ['REPORTS', 'already'],
    ] as const) {
      const look = await items()
      const page = await browser.post(
        '/v1/edit',
        {
          id: shared,
          changeId: boss.changeId(),
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          baseRevision: numberIn(look),
          edits: [{ edit: 'addFolder', name }],
        },
        boss.shows,
      )
      expect(page.status).toBe(400)
      expect(page.json).toMatchObject({ error: { refused: 'invalid', message: saying(reason) } })
      expect(page.text).not.toMatch(/one_name|folder_name_check|Postgres/)
      expect(await boss.tryEdit(shared, [{ edit: 'addFolder', name }])).toMatchObject({
        refused: 'invalid',
        message: saying(reason),
      })
    }
    const after = await items()
    expect(numberIn(after)).toBe(numberIn(previous))
    expect(listIn(after, 'items', Schema.Struct({ id: Schema.String, title: Schema.String }))).toEqual([
      { id: folder, title: 'Reports' },
    ])
    expect(errors).toEqual([])
  } finally {
    await office.close()
    await place.drop()
  }
}, 60_000)
