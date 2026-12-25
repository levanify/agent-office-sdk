import type { Role } from '@office/core'
import { keyFrom } from '@office/server'
import {
  agentOf,
  Caller,
  comesIn,
  company,
  leaves,
  peopleOf,
  whomOf,
  good,
  joins,
  type Company,
} from '../server/test-office.ts'
import { makeMarkedFiles, sharesWith, takesFrom, type MarkedFiles } from './marked-files.ts'
import type { RealOffice } from './office-with-real-files.ts'

export interface AtTheDoor {
  readonly name: string
  readonly who: Caller | undefined
  readonly may: Role | undefined
}
export interface Crowd {
  readonly acme: Company
  readonly rival: Company
  readonly files: MarkedFiles
  readonly insiders: readonly AtTheDoor[]
  readonly outsiders: readonly AtTheDoor[]
  readonly people: Readonly<Record<'vic' | 'com' | 'edi' | 'otto' | 'gone' | 'left', Caller>>
  readonly mcp: Readonly<Record<string, string>>
}

export async function crowd(its: RealOffice): Promise<Crowd> {
  const { office } = its,
    stranger = peopleOf(office).person('stranger'),
    acme = await company(office, 'acme'),
    rival = await company(office, 'rival')
  const [vic, com, edi, otto, gone, left, drafter] = await Promise.all(
    (['vic', 'com', 'edi', 'otto', 'gone', 'left', 'drafter'] as const).map((name) =>
      joins(office, acme, name, 'editor'),
    ),
  )
  if (
    vic === undefined ||
    com === undefined ||
    edi === undefined ||
    otto === undefined ||
    gone === undefined ||
    left === undefined ||
    drafter === undefined
  )
    throw new Error('Somebody is missing')
  const files = await makeMarkedFiles(acme, drafter)
  for (const id of files.all) {
    for (const [name, role] of [
      ['vic', 'viewer'],
      ['com', 'commenter'],
      ['edi', 'editor'],
      ['gone', 'editor'],
      ['left', 'editor'],
    ] as const)
      await sharesWith(acme.boss, id, whomOf(acme, name), role)
    good(
      await acme.boss.approve(
        await acme.boss.send('share', { id, change: { kind: 'restrict', on: true }, changeId: acme.boss.changeId() }),
      ),
    )
  }
  for (const who of [gone, left]) for (const id of files.all) good(await who.send('fetch', { id, what: 'content' }))
  const agents = { left: await agentOf(left) },
    mcp: Readonly<Record<string, string>> = Object.fromEntries<string>(
      await Promise.all(
        Object.entries({ vic, edi, otto, rival: rival.boss, gone }).map(
          async ([name, who]) => [name, (await agentOf(who)).key] as const,
        ),
      ),
    )
  for (const id of files.all) await takesFrom(acme.boss, id, whomOf(acme, 'gone'))
  await leaves(office, acme, 'left')
  const person = (name: string, who: Caller | undefined, may?: Role): AtTheDoor => ({ name, who, may })
  return {
    acme,
    rival,
    files,
    people: { vic, com, edi, otto, gone, left },
    mcp,
    insiders: [
      person('a viewer', vic, 'viewer'),
      person('a commenter', com, 'commenter'),
      person('an editor', edi, 'editor'),
      person('a reading agent of a viewer', await agentOf(vic, true), 'viewer'),
      person('an agent of an editor', await agentOf(edi), 'editor'),
    ],
    outsiders: [
      person('an editor without this file', otto),
      person('an agent of an editor without this file', await agentOf(otto)),
      person('somebody whose access was taken away', gone),
      person('somebody of another organisation', rival.boss),
      person('an agent of another organisation', await agentOf(rival.boss)),
      person('somebody who belongs to no organisation', comesIn(office, stranger.id, `alone:${stranger.id}`)),
      person('the same person who names this organisation', comesIn(office, stranger.id, acme.id)),
      person('somebody who left', left),
      person('an agent of somebody who left', agents.left),
      person('a guessed key', new Caller(office, keyFrom({ authorization: `Bearer ${'0'.repeat(64)}` }))),
      person('nobody', undefined),
    ],
  }
}
