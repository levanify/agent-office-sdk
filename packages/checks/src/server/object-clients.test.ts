import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { fileToEmbed } from '../decks/files-to-embed.ts'
import { moviePoster } from '../decks/try-deck.ts'
import { openFiles, sent } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Connect = (who: Caller, origin: string) => OfficeActionClient
const at = 'Slide 1/Budget'
async function compare(surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, office, acme, origin } = files
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Plan', in: acme.shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Plan' }])
    const editor = await joins(office, acme, 'clara', 'editor'),
      agent = await agentOf(editor),
      client = connect(agent, origin),
      viewer = connect(await agentOf(await joins(office, acme, 'vera', 'viewer')), origin),
      outsider = connect(await agentOf((await company(office, 'outside')).boss), origin)
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, `${surface} ${operation}`).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const first = fileToEmbed('xlsx', 'Budget 2026'),
      second = fileToEmbed('docx', 'Dear reader')
    const uploads = {
      first: await sent(agent, 'Budget.xlsx', first),
      second: await sent(agent, 'Letter.docx', second),
      macros: await sent(agent, 'Macro.xlsx', fileToEmbed('xlsx', 'Budget', true)),
      preview: await sent(agent, 'Budget.png', moviePoster),
    }
    const send = async (edit: { readonly edit: string } & Record<string, unknown>, changeId = agent.changeId()) => {
      const { revision, request, seen } = good(await client.act('fetch', { id, what: 'outline' }))
      return client.act('edit', { id, baseRevision: revision, request, seen: [seen], changeId, edits: [edit] })
    }
    const about = async (who: OfficeActionClient): Promise<unknown> => {
      const reply = await who.act('fetch', { id, what: 'object', place: `Embedded file of ${at}` })
      return isRefusal(reply)
        ? reply.refused
        : Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(reply.objects?.[0]?.text ?? 'null'))
    }
    const embedded = async (who: OfficeActionClient) => {
      const { url, copy } = good(await who.act('download', { id, format: 'office' }))
      if (url === undefined) throw new Error('Missing download address')
      const file = OfficePackage.open(new Uint8Array(await (await fetch(url)).arrayBuffer()))
      return { copy, files: file.paths.filter((p) => p.includes('embeddings/')).map((p) => file.bytes(p)) }
    }
    const command = good(await client.act('fetch', { id, what: 'capabilities', place: 'deck.setObject' }))
    record(
      'discover the command',
      ['editor', 'allowed'],
      [command.operations?.[0]?.role, command.operations?.[0]?.permission],
    )
    const macros = await send({ edit: 'setObject', at: 'Slide 1', upload: uploads.macros })
    record('macros', 'unsupported', isRefusal(macros) ? macros.refused : macros.status)
    const insert = {
        edit: 'setObject',
        at: 'Slide 1',
        upload: uploads.first,
        preview: uploads.preview,
        name: 'Budget',
      },
      key = agent.changeId()
    const made = good(await send(insert, key)),
      again = good(await send(insert, key))
    record('retry one insertion', true, made.change === again.change)
    record(
      'facts',
      { kind: 'spreadsheet', bytes: first.length, preview: 'picture', linked: false },
      await about(client),
    )
    record('editor download', { copy: 'full', files: [first] }, await embedded(client))
    record('viewer download', { copy: 'clean', files: [] }, await embedded(viewer))
    record('viewer facts', 'not_allowed', await about(viewer))
    record('other organisation', 'not_found', await about(outsider))
    const changed = good(await send({ edit: 'setObject', at, upload: uploads.second }))
    record(
      'replaced facts',
      { kind: 'document', bytes: second.length, preview: 'icon', linked: false },
      await about(client),
    )
    record('replaced download', { copy: 'full', files: [second] }, await embedded(client))
    if (changed.change === undefined) throw new Error('The replacement has no change to undo')
    good(
      await client.act('undo', {
        of: [changed.change],
        changeId: agent.changeId(),
        request: changed.request,
        seen: [changed.seen],
      }),
    )
    record('undone download', { copy: 'full', files: [first] }, await embedded(client))
    process.stdout.write(
      `OBJECT_OBSERVATIONS ${JSON.stringify(rows.map(({ operation }) => ({ surface, operation })))}\n`,
    )
    return rows.map((r) => r.actual)
  } finally {
    await files.close()
  }
}
it('P05 F04 embeds, reads, replaces and undoes an object with the installed SDK [cap:SL-35] [cap:CMD-DECK-SET-OBJECT]', async () => {
  expect(await withInstalledClient(async (connect) => compare('sdk', connect))).toHaveLength(11)
}, 120000)
it('P05 F04 embeds, reads, replaces and undoes the same object over HTTP and MCP [cap:SL-35] [cap:CMD-DECK-SET-OBJECT]', async () => {
  const http = await compare('http', (who, origin) =>
    actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare('mcp', (who, origin) => actionClient((name, body) => overMcp(who, origin).send(name, body)))
  expect(mcp).toEqual(http)
}, 120000)
it('F04 F06 downloads a slide with several embedded files, each byte for byte, as an editor and as a viewer [cap:SL-35]', async () => {
  const files = await openFiles()
  try {
    const { boss, office, acme } = files,
      id = idIn(await boss.do('create', { type: 'deck', title: 'Annexes', in: acme.shared })),
      annexes = [fileToEmbed('xlsx', 'Budget'), fileToEmbed('docx', 'Dear reader'), fileToEmbed('pptx', 'Kickoff')]
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const preview = await sent(boss, 'Look.png', moviePoster)
    for (const [i, bytes] of annexes.entries()) {
      const upload = await sent(boss, `Annex ${i + 1}.bin`, bytes)
      await boss.edit(id, [{ edit: 'setObject', at: 'Slide 1', upload, ...(i === 1 ? { preview } : {}) }])
    }
    const viewer = await joins(office, acme, 'vera', 'viewer')
    const embedded = async (who: Caller) => {
      const { url } = Schema.decodeUnknownSync(Schema.Struct({ url: Schema.String }))(
          await who.do('download', { id, format: 'office' }),
        ),
        file = OfficePackage.open(new Uint8Array(await (await fetch(url)).arrayBuffer()))
      return file.paths
        .filter((path) => path.includes('embeddings/'))
        .toSorted((a, b) => (a < b ? -1 : 1))
        .map((path) => file.bytes(path))
    }
    const given = await embedded(boss)
    expect(given).toHaveLength(3)
    for (const bytes of annexes) expect(given).toContainEqual(bytes)
    expect(await embedded(viewer)).toEqual([])
  } finally {
    await files.close()
  }
}, 120000)
