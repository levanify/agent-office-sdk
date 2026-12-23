import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import type { DocumentEdit } from '@office/doc'
import { OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, emailOf, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Values = Extract<DocumentEdit, { readonly edit: 'populate' }>['values']
const everything = (file: Uint8Array): string => {
  const parts = OfficePackage.open(file)
  return parts.paths.map((path) => path + textOfBytes(parts.bytes(path) ?? new Uint8Array())).join('\n')
}
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { acme, mia, boss, office, origin } = files
    const who = await agentOf(mia),
      connect = access(origin),
      client = connect(who)
    const template = idIn(await boss.do('create', { type: 'document', title: 'Letter', in: acme.shared }))
    const blocks = ['Dear {{client}},', 'Account {{account}}', 'Note: {{note?}}', 'Phone: {{phone?}}']
    await boss.edit(template, [
      { edit: 'insertBlocks', where: 'end', blocks: blocks.map((paragraph) => ({ paragraph })) },
    ])
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const check = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, surface + ' ' + operation).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const texts = async (id: string) =>
      good(await client.act('fetch', { id, what: 'content' })).text?.map((entry) => entry.text)
    const ask = async (id: string, edits: readonly DocumentEdit[]) => {
      const view = good(await client.act('fetch', { id, what: 'content' }))
      return {
        id,
        request: view.request,
        seen: [view.seen],
        baseRevision: view.revision,
        changeId: who.changeId(),
        edits: [...edits],
      }
    }
    const copyFor = async (title: string, values: Values) => {
      const made = good(
        await client.act('create', {
          type: 'document',
          title,
          from: template,
          in: acme.shared,
          changeId: who.changeId(),
        }),
      )
      const id = idIn(made)
      return { id, reply: await client.act('edit', await ask(id, [{ edit: 'populate', values, requireAll: true }])) }
    }
    const ada = await copyFor('Ada', { client: 'Ada Alpha', account: 'ACC-1001', note: 'Signed in May' }),
      ben = await copyFor('Ben', { client: 'Ben Beta', account: 'ACC-2002', phone: '555 0199' })
    expect(ada.reply).not.toHaveProperty('refused')
    check('two copies filled', [false, false], [isRefusal(ada.reply), isRefusal(ben.reply)])
    check(
      'different optional fields',
      [
        ['Dear Ada Alpha,', 'Account ACC-1001', 'Note: Signed in May', 'Phone: '],
        ['Dear Ben Beta,', 'Account ACC-2002', 'Note: ', 'Phone: 555 0199'],
      ],
      [await texts(ada.id), await texts(ben.id)],
    )
    const secrets = {
      ada: ['Ada Alpha', 'ACC-1001', 'Signed in May'],
      ben: ['Ben Beta', 'ACC-2002', '555 0199'],
    }
    const found = async (id: string, copy: Caller) => {
      const all = everything(await given(copy, id))
      return [secrets.ada, secrets.ben].map((words) => words.filter((word) => all.includes(word)).length)
    }
    const open = async (actor: Caller, id: string) => {
      const reply = await connect(await agentOf(actor)).act('fetch', { id, what: 'content' })
      return isRefusal(reply) ? reply.refused : 'ok'
    }
    check('private until shared', ['not_found', 'not_found'], [await open(boss, ada.id), await open(boss, ben.id)])
    const viewer = await joins(office, acme, 'reader', 'viewer')
    for (const { id } of [ada, ben]) {
      const change = { kind: 'give', to: emailOf(acme, 'reader'), role: 'viewer' }
      good(await mia.approve(await mia.send('share', { id, change, changeId: mia.changeId() })))
    }
    check(
      'every package part, full copy',
      [
        [3, 0],
        [0, 3],
      ],
      [await found(ada.id, mia), await found(ben.id, mia)],
    )
    check(
      'every package part, clean copy',
      [
        [3, 0],
        [0, 3],
      ],
      [await found(ada.id, viewer), await found(ben.id, viewer)],
    )
    const past = async (id: string) => {
      const said = JSON.stringify(good(await client.act('fetch', { id, what: 'history' })))
      return [...secrets.ada, ...secrets.ben, 'Ada', 'Ben'].filter((word) => said.includes(word)).length
    }
    check('template history names nobody', 0, await past(template))
    check('template keeps its slots', blocks, await texts(template))
    const poor = await copyFor('Cleo', { client: 'Cleo' })
    check(
      'missing required value',
      ['invalid', true],
      [isRefusal(poor.reply) ? poor.reply.refused : 'ok', /account.*paragraph 2/.test(JSON.stringify(poor.reply))],
    )
    check('refused copy is unfilled', blocks, await texts(poor.id))
    const blank = await client.act(
      'edit',
      await ask(poor.id, [
        { edit: 'populate', values: { client: 'Cleo', account: 'ACC-3', note: null }, requireAll: true },
      ]),
    )
    check(
      'explicit blank',
      ['Dear Cleo,', 'Account ACC-3', 'Note: ', 'Phone: '],
      isRefusal(blank) ? blank.refused : await texts(poor.id),
    )
    check('different tenant', 'not_found', await open((await company(office, 'other')).boss, ada.id))
    process.stdout.write('MERGE_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 T12 fills one separate copy for each recipient through an installed client and finds no data of the other [cap:DO-55]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(11)
}, 120_000)
it('W01 T12 compares separate recipient copies, blanks and refusals over HTTP and MCP [cap:DO-55]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 120_000)
