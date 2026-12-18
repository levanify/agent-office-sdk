import { createPrivateKey } from 'node:crypto'
import { z } from 'zod'
import type { Role } from '@office/core'
import { Browser } from '../server/browser.ts'
import { messageFrom } from '../server/own-application.ts'
import { agentOf, Caller, company, emailOf, good, joins, type Company } from '../server/test-office.ts'
import { idOf, makeMarkedFiles, sharesWith, takesFrom, type MarkedFiles } from './marked-files.ts'
import type { RealOffice } from './office-with-real-files.ts'

export interface AtTheDoor { readonly name: string; readonly who: Caller | undefined; readonly may: Role | undefined }
export interface Crowd { readonly acme: Company; readonly rival: Company; readonly files: MarkedFiles; readonly insiders: readonly AtTheDoor[]; readonly outsiders: readonly AtTheDoor[]; readonly people: Readonly<Record<'vic' | 'com' | 'edi' | 'otto' | 'gone' | 'left', Caller>>; readonly mcp: Readonly<Record<string, string>> }
const Made = z.object({ id: z.string(), algorithm: z.enum(['EdDSA', 'ES256', 'RS256']), issuer: z.string(), audience: z.string(), privateKey: z.string() })

export async function ownUserOf(its: RealOffice, acme: Company, claims: Readonly<Record<string, unknown>> = {}): Promise<Caller> {
  const web = new Browser(its.origin), made = Made.parse((await web.post('/v1/signing-keys', { name: 'Customer app' }, { authorization: `Bearer ${acme.boss.key}` })).json)
  const { token } = z.object({ token: z.string() }).parse((await web.post('/v1/sign-in', { message: messageFrom({ ...made, secret: createPrivateKey(made.privateKey) }, claims) })).json)
  return new Caller(its.office, token)
}
async function mcpKey(its: RealOffice, who: Caller): Promise<string> {
  const asked = good(await its.office.signIn.askFor(who.key, { app: 'claude', appName: 'Claude', kind: 'agent', onlyReads: false, resource: `${its.origin}/mcp`, days: 30 }))
  return good(await its.office.signIn.start(asked.arrival, asked.says.print)).key
}
export async function crowd(its: RealOffice): Promise<Crowd> {
  const { office } = its, acme = await company(office, 'acme'), rival = await company(office, 'rival')
  const [vic, com, edi, otto, gone, left, drafter] = await Promise.all((['vic', 'com', 'edi', 'otto', 'gone', 'left', 'drafter'] as const).map((name) => joins(office, acme, name, 'editor')))
  if (vic === undefined || com === undefined || edi === undefined || otto === undefined || gone === undefined || left === undefined || drafter === undefined) throw new Error('Somebody is missing')
  const files = await makeMarkedFiles(acme, drafter)
  for (const id of files.all) {
    for (const [name, role] of [['vic', 'viewer'], ['com', 'commenter'], ['edi', 'editor'], ['gone', 'editor'], ['left', 'editor']] as const) await sharesWith(acme.boss, id, emailOf(acme, name), role)
    good(await acme.boss.approve(await acme.boss.send('share', { id, change: { kind: 'restrict', on: true }, changeId: acme.boss.changeId() })))
  }
  for (const who of [gone, left]) for (const id of files.all) good(await who.send('fetch', { id, what: 'content' }))
  const agents = { left: await agentOf(left) }, mcp: Readonly<Record<string, string>> = Object.fromEntries<string>(await Promise.all(Object.entries({ vic, edi, otto, rival: rival.boss, gone }).map(async ([name, who]) => [name, await mcpKey(its, who)] as const)))
  for (const id of files.all) await takesFrom(acme.boss, id, emailOf(acme, 'gone'))
  good(await office.settings.removePerson(acme.boss.key, await idOf(left)))
  const person = (name: string, who: Caller | undefined, may?: Role): AtTheDoor => ({ name, who, may })
  return {
    acme, rival, files, people: { vic, com, edi, otto, gone, left }, mcp,
    insiders: [person('a viewer', vic, 'viewer'), person('a commenter', com, 'commenter'), person('an editor', edi, 'editor'), person('a reading agent of a viewer', await agentOf(vic, true), 'viewer'), person('an agent of an editor', await agentOf(edi), 'editor')],
    outsiders: [
      person('an editor without this file', otto), person('an agent of an editor without this file', await agentOf(otto)), person('somebody whose access was taken away', gone), person('somebody of another organisation', rival.boss), person('an agent of another organisation', await agentOf(rival.boss)),
      person('a person whom a customer signed in', await ownUserOf(its, acme)), person('somebody who left', left), person('an agent of somebody who left', agents.left), person('a guessed key', new Caller(office, `ow_${'0'.repeat(64)}`)), person('nobody', undefined),
    ],
  }
}
