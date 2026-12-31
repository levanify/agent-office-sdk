import { readFile } from 'node:fs/promises'
import { readAs, actions, refuse } from '@office/core'
import { Versions } from '@office/server'
import { Ajv2020 } from 'ajv/dist/2020.js'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { cellsIn, openFiles, sheetWith } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, good, holding, idIn, numberIn } from '../server/test-office.ts'
import { inventedVersions } from './invented-versions.ts'
import { Saved } from './saved-contract.ts'

it('C02 reads extended MCP search results and future refusal codes with older contracts [cap:ACTION-SEARCH]', async () => {
  const saved = Schema.decodeUnknownSync(Saved)(
    JSON.parse(await readFile(new URL('../../contract/2026-12-19.json', import.meta.url), 'utf8')),
  )
  const accepts = new Ajv2020({ strict: false, validateFormats: false }).compile(
    Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(saved.actions['search']?.reply),
  )
  const files = await openFiles()
  try {
    const agent = overMcp(await agentOf(files.boss), files.origin)
    const id = await sheetWith(files.boss, 'Earlier client', [[1]], files.acme.shared)
    const result = Schema.decodeUnknownSync(actions.search.reply)(await agent.do('search', { query: 'Earlier client' }))
    expect(result.results).toContainEqual(expect.objectContaining({ id }))
    const added = { id: 'f_next', type: 'future_kind', title: 'Added', preview: 'next' }
    const reply = { ...result, extra: 1, results: [added, ...result.results] }
    expect(accepts(reply)).toBe(true)
    expect(accepts({ ...reply, results: [{ ...added, title: 2 }] })).toBe(false)
    const older = good(new Versions(inventedVersions, () => new Date('2026-12-19')).spoken('2024-02-01'))
    expect(older.answer('search', reply)).toMatchObject({
      extra: 1,
      hits: holding({ id: 'f_next', type: 'future_kind', name: 'Added', preview: 'next' }),
    })
    const unknown = refuse('new_refusal', 'A newer refusal')
    expect(older.answer('search', unknown)).toEqual(unknown)
  } finally {
    await files.close()
  }
}, 120000)

it('C03 refuses misspelled dependencies and future fields before editing through each door [cap:ACTION-EDIT]', async () => {
  const files = await openFiles()
  try {
    const agent = await agentOf(files.boss)
    for (const [index, who] of [agent, overHttp(agent, files.origin).caller, overMcp(agent, files.origin)].entries()) {
      const id = await sheetWith(files.boss, 'Checks ' + String(index), [[8]], files.acme.shared)
      const look = await who.read(id, { place: 'Sheet1!A1' })
      const seen = [idIn(look, 'seen')]
      const request = {
        id,
        request: idIn(look, 'request'),
        seen,
        baseRevision: numberIn(look),
        edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[9]] }],
      }
      for (const extra of [{ reliedon: seen }, { futureInput: true }]) {
        const input = { ...request, ...extra, changeId: who.changeId() }
        expect(Result.isSuccess(readAs(actions.edit.input, input))).toBe(false)
        expect(await who.send('edit', input)).toMatchObject({ refused: 'invalid' })
        expect(numberIn(await files.boss.read(id))).toBe(numberIn(look))
        expect(await cellsIn(files.boss, id, 'Sheet1!A1')).toEqual([[8]])
      }
      const valid = { ...request, reliedOn: seen, changeId: who.changeId() }
      expect(Result.isSuccess(readAs(actions.edit.input, valid))).toBe(true)
      const saved = good(await who.send('edit', valid))
      expect(numberIn(saved)).toBe(numberIn(look) + 1)
      expect(numberIn(good(await who.send('edit', valid)))).toBe(numberIn(saved))
      expect(await cellsIn(files.boss, id, 'Sheet1!A1')).toEqual([[9]])
    }
  } finally {
    await files.close()
  }
}, 120000)
