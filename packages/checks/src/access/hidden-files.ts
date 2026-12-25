import { expect, vi } from 'vitest'
import type { Office } from '@office/server'
import { company, idIn, joins, type Caller, type Place } from '../server/test-office.ts'
import { goesLive } from '../server/live-person.ts'

export interface Way {
  readonly name: string
  readonly hidden: () => Promise<unknown>
  readonly none: () => Promise<unknown>
}
export interface HiddenFiles {
  readonly boss: Caller
  readonly hidden: string
  readonly ways: readonly Way[]
}
const noId = (kind: string): string => `${kind}_${'0'.repeat(22)}`
export async function hiddenFiles(place: Place, office: Office, places: number): Promise<HiddenFiles> {
  const { ask } = place.database,
    acme = await company(office, 'acme'),
    { boss } = acme,
    ann = await joins(office, acme, 'ann', 'editor'),
    first = await folder(boss, acme.shared, 'With'),
    second = await folder(boss, acme.shared, 'Without')
  for (const where of [first, second]) for (let n = 0; n < 8; n++) await sheet(boss, `Open ${n}`, where)
  const hidden = await sheet(boss, 'Secret one', first),
    elsewhere = await sheet(boss, 'Secret two'),
    away = await folder(boss, undefined, 'Away')
  const change = idIn(
    await boss.edit(hidden, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Quokka', 5]] }]),
    'change',
  )
  await ask('update artifact set restricted = true where id = $1', [hidden])
  await vi.waitFor(
    async () => {
      expect(await ask('select id from job')).toEqual([])
    },
    { timeout: 120_000, interval: 200 },
  )
  for (const id of [hidden, elsewhere])
    await ask(
      `insert into search_entry (organisation_id, artifact_id, place, shown_at, title, text, role, print) select $1, $2, 'p' || n, 'Sheet1!A' || n, '', 'quokka number ' || n, 1, 'x' from generate_series(1, ${places}) n`,
      [acme.id, id],
    )
  await ask('analyze')
  const one = (name: string, act: (id: string) => Promise<unknown>, id = hidden, none = noId('a')): Way => ({
    name,
    hidden: () => act(id),
    none: () => act(none),
  })
  const fetches = (what: string, id?: string, none?: string): Way =>
    one(
      `fetch ${what}${id === undefined ? '' : ` of ${id.slice(0, 1)}`}`,
      (which) => ann.send('fetch', { id: which, what }),
      id,
      none,
    )
  return {
    boss,
    hidden,
    ways: [
      ...[
        'outline',
        'content',
        'object',
        'capabilities',
        'history',
        'trace',
        'checks',
        'macros',
        'addIns',
        'comments',
        'picture',
      ].map((what) => fetches(what)),
      fetches('outline', elsewhere),
      fetches('items', away, noId('f')),
      one('download', (id) => ann.send('download', { id, format: 'office' })),
      one('open', (id) => ann.send('open', { id })),
      one('go live', (id) => goesLive(office, ann, id).next('closed')),
      one('undo', (id) => ann.send('undo', { of: [id], changeId: ann.changeId() }), change, noId('c')),
      one('list a folder', (id) => ann.do('fetch', { id, what: 'items' }), first, second),
      one('latest in a folder', (where) => ann.do('search', { where }), first, second),
      one('search', (query) => ann.do('search', { query }), 'quokka', 'qvokvz'),
    ],
  }
}
const folder = async (boss: Caller, where: string | undefined, title: string): Promise<string> =>
  idIn(await boss.do('create', { type: 'folder', title, ...(where === undefined ? {} : { in: where }) }))
const sheet = async (boss: Caller, title: string, where?: string): Promise<string> =>
  idIn(await boss.do('create', { type: 'spreadsheet', title, ...(where === undefined ? {} : { in: where }) }))
