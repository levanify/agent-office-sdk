import { actionClient, type OfficeActionClient } from '@office/core'
import { expect, it } from 'vitest'
import { flatCompound } from '../engines/compound-bytes.ts'
import { lockedParts } from '../engines/office-lock.ts'
import { cellsIn, given, sent, sheetWith, textsOf } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { locked, lockedOffice, opens, password, refusedIn, type LockedOffice } from './locked-files.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, saying, type Caller } from './test-office.ts'

async function book({ boss, acme }: LockedOffice): Promise<Uint8Array> {
  return given(boss, await sheetWith(boss, 'Prices', [[5, 7, '=A1*B1']], acme.shared))
}
async function exercise(its: LockedOffice, connect: (who: Caller) => OfficeActionClient): Promise<void> {
  const { boss, acme, origin } = its,
    agent = await agentOf(boss),
    client = connect(agent),
    from = await sent(boss, 'Locked.xlsx', locked(await book(its))),
    wish = {
      type: 'spreadsheet',
      title: 'Locked',
      in: acme.shared,
      from,
      asNew: true,
      changeId: agent.changeId(),
    } as const,
    asked = await client.act('create', wish)
  expect(asked).toMatchObject({
    refused: 'password_needed',
    message: saying(`${origin}/uploads/${from}/password`),
  })
  const wrong = await opens(origin, boss, from, { password: 'wrong staple' })
  expect([wrong.status, refusedIn(wrong.json).refused]).toEqual([403, 'wrong_password'])
  expect(await client.act('create', wish)).toHaveProperty('refused', 'password_needed')
  for (const _ of ['first', 'after a lost answer'])
    expect(await opens(origin, boss, from, { password })).toMatchObject({ status: 200, json: { status: 'done' } })
  const made = good(await client.act('create', wish))
  expect(await cellsIn(boss, idIn(made), 'Sheet1!A1:C1')).toEqual([[5, 7, 35]])
  expect(good(await client.act('create', wish))).toHaveProperty('id', made.id)
}

it('T14 F04 opens a locked workbook upload after a person enters its password, for the installed SDK client [cap:SH-72]', async () => {
  const its = await lockedOffice()
  try {
    await withInstalledClient(async (connect) => exercise(its, connect))
    expect(its.noted).toEqual([])
  } finally {
    await its.close()
  }
}, 180_000)
it('T14 F04 opens a locked workbook upload after a person enters its password, over HTTP and MCP [cap:SH-72]', async () => {
  const its = await lockedOffice()
  try {
    for (const over of [(who: Caller) => overHttp(who, its.origin).caller, (who: Caller) => overMcp(who, its.origin)])
      await exercise(its, (who) => actionClient((name, body) => over(who).send(name, body)))
    expect(its.noted).toEqual([])
  } finally {
    await its.close()
  }
}, 180_000)
it('F04 opens a locked Word upload on the page of its owner and brings changes back as a draft [cap:DO-65]', async () => {
  const its = await lockedOffice()
  try {
    const { boss, acme, web } = its,
      id = idIn(await boss.do('create', { type: 'document', title: 'Plan', in: acme.shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Confidential margin' }] }])
    const from = await sent(boss, 'Plan.docx', locked(await given(boss, id))),
      path = `/uploads/${from}/password`,
      visitor = web(boss),
      page = await visitor.get(path)
    expect([page.status, page.text]).toEqual([200, saying('Plan.docx')])
    expect(await web({ key: 'nobody' }).get(path)).toHaveProperty('status', 303)
    const wrong = await visitor.post(path, new URLSearchParams({ password: 'wrong staple' }))
    expect(wrong.text).toContain('This password does not open the file')
    expect(wrong.text).not.toContain('wrong staple')
    const opened = await visitor.post(path, new URLSearchParams({ password }))
    expect([opened.status, opened.text]).toEqual([200, saying('The file is open')])
    const back = await boss.do('create', { type: 'document', title: 'Plan', from })
    expect(back).toMatchObject({ id, existed: true })
    const copy = await boss.do('create', { type: 'document', title: 'Copy', in: acme.shared, from, asNew: true })
    expect(await textsOf(boss, idIn(copy))).toEqual(['Confidential margin'])
    expect(its.noted).toEqual([])
  } finally {
    await its.close()
  }
}, 180_000)
it('F04 lets only the person who sent a locked file open it and limits the tries [cap:SH-72]', async () => {
  const its = await lockedOffice()
  try {
    const { office, acme, boss, origin } = its,
      from = await sent(boss, 'Locked.xlsx', locked(await book(its))),
      asked = good(
        await office.signIn.askFor(boss.key, {
          app: 'chat',
          appName: 'Chat',
          kind: 'agent',
          onlyReads: false,
          resource: `${origin}/mcp`,
          days: 30,
        }),
      ),
      inChat = good(await office.signIn.start(asked.arrival, asked.says.print))
    for (const [says, who, status] of [
      ['an editor of the same organisation', await joins(office, acme, 'mia', 'editor'), 404],
      ['another organisation', (await company(office, 'outside')).boss, 404],
      ['a session that only reads', await agentOf(boss, true), 404],
      ['a chat agent', inChat, 404],
      ['nobody', { key: 'x'.repeat(40) }, 401],
    ] as const)
      expect((await opens(origin, who, from, { password })).status, says).toBe(status)
    expect((await opens(origin, boss, 'up_nothing', { password })).status).toBe(404)
    for (const body of [{}, { password: '' }, { password: 7 }, { password: 'x'.repeat(256) }, [password]])
      expect((await opens(origin, boss, from, body)).status).toBe(400)
    const outside = (await company(office, 'guessing')).boss,
      guesses = Array.from({ length: 80 }, () => opens(origin, outside, from, { password: 'guess' }))
    expect(new Set((await Promise.all(guesses)).map(({ status }) => status))).toEqual(new Set([404]))
    const answers: string[] = []
    for (let i = 0; i < 25 && answers.at(-1) !== 'too_many'; i++)
      answers.push(refusedIn((await opens(origin, boss, from, { password: `guess ${i}` })).json).refused)
    expect(new Set(answers)).toEqual(new Set(['wrong_password', 'too_many']))
    expect(await opens(origin, boss, from, { password })).toHaveProperty('status', 429)
    expect(its.noted).toEqual([])
  } finally {
    await its.close()
  }
}, 180_000)
it('F04 refuses damaged, shortened, unknown and unlocked uploads as answers and keeps the server working [cap:SH-72]', async () => {
  const its = await lockedOffice()
  try {
    const { boss, origin } = its,
      plain = await book(its),
      parts = lockedParts(plain, password),
      changed = (name: string, change: (bytes: Buffer) => Uint8Array) =>
        flatCompound(
          new Map([...parts].map(([path, bytes]) => [path, path === name ? change(Buffer.from(bytes)) : bytes])),
        ),
      said = (from: RegExp, to: string) =>
        changed('EncryptionInfo', (bytes) =>
          Buffer.concat([bytes.subarray(0, 8), Buffer.from(bytes.toString('utf8', 8).replace(from, to))]),
        ),
      flipped = changed('EncryptedPackage', (bytes) => {
        bytes.writeUInt8(bytes.readUInt8(40) ^ 1, 40)
        return bytes
      })
    for (const [says, bytes, refused] of [
      ['a changed byte', flipped, 'invalid'],
      ['a shortened file', flatCompound(parts).slice(0, 4096), 'invalid'],
      ['an unknown cipher', said(/cipherAlgorithm="AES"/g, 'cipherAlgorithm="RC2"'), 'unsupported'],
      ['too much work', said(/spinCount="\d+"/, 'spinCount="4000000000"'), 'unsupported'],
      ['another container', flatCompound(new Map([['Something', new Uint8Array(5000)]])), 'unsupported'],
    ] as const) {
      const from = await sent(boss, 'Locked.xlsx', bytes),
        answer = await opens(origin, boss, from, { password })
      expect(refusedIn(answer.json).refused, says).toBe(refused)
      expect(answer.text, says).not.toContain(password)
      const made = await boss.send('create', { type: 'spreadsheet', title: 'x', from, changeId: boss.changeId() })
      expect(made, says).toHaveProperty('refused')
    }
    const open = await sent(boss, 'Open.xlsx', plain)
    expect(await opens(origin, boss, open, { password })).toMatchObject({ status: 200, json: { status: 'done' } })
    expect(
      await cellsIn(
        boss,
        idIn(await boss.do('create', { type: 'spreadsheet', title: 'x', from: open, asNew: true })),
        'Sheet1!C1',
      ),
    ).toEqual([[35]])
  } finally {
    await its.close()
  }
}, 180_000)
