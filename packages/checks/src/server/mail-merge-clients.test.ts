import { actionClient, isRefusal, type actions, type OfficeActionClient } from '@office/core'
import { OfficePackage, textOfBytes, unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Job = NonNullable<(typeof actions.download.input.Encoded)['mergeJob']>
type Recipient = Extract<Job, { readonly action: 'document.mailMerge' }>['recipients'][number]
const ada = { name: 'Ada / Köln', values: { client: 'Ada Alpha', account: 'ACC-1001', note: 'Signed in May' } },
  ben = { name: 'ada - köln', values: { client: 'Ben Beta', account: 'ACC-2002', phone: '555 0199' } },
  cleo = { name: 'Cleo', values: { client: 'Cleo Gamma' } },
  dan = { values: { client: 'Dan Delta', account: 'ACC-4004', note: null } }
const words = [ada, ben, cleo, dan].map(({ values }) => Object.values(values).filter((v) => v !== null))
const everything = (file: Uint8Array): string => {
  const parts = OfficePackage.open(file)
  return parts.paths.map((path) => path + textOfBytes(parts.bytes(path) ?? new Uint8Array())).join('\n')
}
async function exercise(surface: 'sdk' | 'http' | 'mcp', access: (origin: string) => Connect) {
  const files = await openFiles()
  try {
    const { acme, mia, boss, office, origin } = files,
      connect = access(origin),
      client = connect(await agentOf(mia))
    const id = idIn(await boss.do('create', { type: 'document', title: 'Letter', in: acme.shared }))
    const blocks = ['Dear {{client}},', 'Account {{account}}', 'Note: {{note?}}', 'Phone: {{phone?}}']
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: blocks.map((paragraph) => ({ paragraph })) }])
    const look = async () => good(await client.act('fetch', { id, what: 'content' }))
    const { revision } = await look()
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
    const merge = (requestId: string, recipients: readonly Recipient[], who = client, more: object = {}) =>
      who.act('download', {
        id,
        format: 'office',
        mergeJob: { action: 'document.mailMerge', requestId, revision, name: 'Letters', recipients },
        ...more,
      })
    const cancel = (requestId: string, who = client) =>
      who.act('download', { id, format: 'office', mergeJob: { action: 'document.cancelMerge', requestId } })
    const outcome = (reply: unknown) => (isRefusal(reply) ? reply.refused : 'ok')
    const made = await merge('letters-1', [ada, ben, cleo, dan])
    expect(outcome(made)).toBe('ok')
    const { url, mergeOutput } = good(made)
    const names = ['Ada - Köln.docx', 'ada - köln (2).docx', 'Letters 4.docx']
    check(
      'an outcome for every recipient',
      [names.map((name, i) => ({ row: [1, 2, 4][i], name })), [[3, 'invalid', true]]],
      [mergeOutput?.files, mergeOutput?.refused.map((r) => [r.row, r.refused, /account.*paragraph 2/.test(r.message)])],
    )
    const get = async (address: unknown) => fetch(Schema.decodeUnknownSync(Schema.String)(address))
    const zip = async (address: unknown) => {
      const answer = await get(address)
      expect(answer.status).toBe(200)
      return unpackFiles(new Uint8Array(await answer.arrayBuffer()))
    }
    const packed = await zip(url)
    check('one file for each copy', names, [...packed.keys()])
    check(
      'no value of another recipient in any part',
      [
        [3, 0, 0, 0],
        [0, 3, 0, 0],
        [0, 0, 0, 2],
      ],
      [...packed.values()].map((file) => {
        const all = everything(file)
        return words.map((own) => own.filter((word) => all.includes(word)).length)
      }),
    )
    const unused = good(await merge('letters-1', [ada, ben, cleo, dan])),
      again = good(await merge('letters-1', [ada, ben, cleo, dan]))
    check('the earlier link ended', false, (await get(unused.url)).ok)
    const same = await zip(again.url)
    check(
      'the same request gives the same files',
      [true, names.map(() => true)],
      [
        JSON.stringify(again.mergeOutput) === JSON.stringify(mergeOutput),
        [...packed].map(([name, bytes]) => Buffer.from(bytes).equals(same.get(name) ?? new Uint8Array())),
      ],
    )
    check('other content under one request', 'invalid', outcome(await merge('letters-1', [ada])))
    const blank = await merge('letters-2', [cleo, { values: { client: 'Eve', account: 'ACC-5', other: 1 } }])
    check(
      'no recipient could be filled',
      ['invalid', true],
      [outcome(blank), isRefusal(blank) && /Row 1.*account.*Row 2.*other/.test(blank.message)],
    )
    const viewer = connect(await agentOf(await joins(office, acme, 'reader', 'viewer'))),
      commenter = connect(await agentOf(await joins(office, acme, 'critic', 'commenter'))),
      outsider = connect(await agentOf((await company(office, 'other')).boss)),
      editor = connect(await agentOf(boss))
    check(
      'only editors merge',
      ['not_allowed', 'not_allowed', 'not_found'],
      [
        outcome(await merge('letters-3', [ada], viewer)),
        outcome(await merge('letters-3', [ada], commenter)),
        outcome(await merge('letters-3', [ada], outsider)),
      ],
    )
    check(
      'a request belongs to its caller',
      ['cancelled', 'ok'],
      [good(await cancel('letters-1', editor)).status, outcome(await merge('letters-1', [ada, ben, cleo, dan]))],
    )
    const last = good(await merge('letters-1', [ada, ben, cleo, dan]))
    check('cancelled', 'cancelled', good(await cancel('letters-1')).status)
    check('cancelled again', 'cancelled', good(await cancel('letters-1')).status)
    check(
      'a cancelled request has no files',
      [false, 'invalid'],
      [(await get(last.url)).ok, outcome(await merge('letters-1', [ada, ben, cleo, dan]))],
    )
    await cancel('letters-4')
    check('cancelled before it came', 'invalid', outcome(await merge('letters-4', [ada])))
    const many = Array.from({ length: 501 }, () => dan)
    check(
      'limits and other options',
      ['invalid', 'invalid', 'invalid', 'invalid'],
      [
        outcome(await merge('letters-5', many)),
        outcome(await merge('letters-5', [])),
        outcome(await merge('letters-5', [dan], client, { format: 'pdf' })),
        outcome(await merge('letters-5', [dan], client, { numbersOnly: true })),
      ],
    )
    const history = JSON.stringify(good(await client.act('fetch', { id, what: 'history' })))
    const after = await look()
    check(
      'the template is as it was',
      [revision, blocks, 0],
      [after.revision, after.text?.map((t) => t.text), words.flat().filter((word) => history.includes(word)).length],
    )
    await boss.edit(id, [{ edit: 'setText', at: 'paragraph 3', text: 'Note: none' }])
    check('an older template', 'changed_since', outcome(await merge('letters-6', [dan])))
    const sheet = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Book', in: acme.shared }))
    const book = await client.act('download', {
      id: sheet,
      format: 'office',
      mergeJob: { action: 'document.mailMerge', requestId: 'letters-7', revision: 0, name: 'Books', recipients: [dan] },
    })
    check('another file type', 'invalid', outcome(book))
    process.stdout.write('MAIL_MERGE_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('W01 T12 makes one ZIP with a file for each recipient through an installed client, again and cancelled [cap:DO-55]', async () => {
  expect(await withInstalledClient(async (connect) => exercise('sdk', () => connect))).toHaveLength(17)
}, 180_000)
it('W01 T12 compares merge files, refusals, rights and cancelling over HTTP and MCP [cap:DO-55]', async () => {
  const http = await exercise(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await exercise(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
}, 180_000)
