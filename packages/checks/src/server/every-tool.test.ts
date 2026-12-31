import { readAs, actions, isRefusal, type ActionName } from '@office/core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Effect, Result, Schema } from 'effect'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { Browser } from './browser.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import {
  agentOf,
  company,
  good,
  headersOf,
  idIn,
  joins,
  numberIn,
  peopleOf,
  type Caller,
  type Company,
} from './test-office.ts'
import { cell, examples, isListed, shows, type Input, type Scene } from './tool-examples.ts'

const doors = { HTTP: (who: Caller, at: string): Caller => overHttp(who, at).caller, MCP: overMcp },
  names = Object.values(examples).map(({ name }) => name),
  isRead = (name: ActionName): boolean => actions[name].kind === 'reads',
  writes = names.filter((name) => !isRead(name))
const once = (name: ActionName, input: Input): Input =>
  isRead(name) ? input : { changeId: `g1-${crypto.randomUUID()}`, ...input }
const Body = Schema.Record(Schema.String, Schema.Unknown),
  Said = Schema.Struct({ result: Schema.Struct({ structuredContent: Body }) })
const lasting = Schema.Struct({
  id: Schema.optional(Schema.String),
  change: Schema.optional(Schema.String),
  uploadId: Schema.optional(Schema.String),
  approvalUrl: Schema.optional(Schema.String),
  session: Schema.optional(Schema.String),
  status: Schema.optional(Schema.String),
})

describe.each(['HTTP', 'MCP'] as const)('every tool over %s', (door) => {
  let its: RealOffice, acme: Company, viewer: Caller
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
    await joins(its.office, acme, 'otto')
    viewer = await joins(its.office, acme, 'vic', 'viewer')
  }, 120_000)
  afterAll(async () => {
    await its.close()
  })
  const scene = async (name: ActionName, visitor?: Caller): Promise<Scene> => {
    const { boss } = acme,
      file = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Plan', in: acme.shared })),
      made = await boss.edit(file, [cell('A1', 1)]),
      who = doors[door](visitor ?? (examples[name].isPersonOnly === true ? boss : await agentOf(boss)), its.origin)
    return { acme, boss, who, file, revision: numberIn(made), change: idIn(made, 'change') }
  }
  const revisionOf = async ({ boss, file }: Scene): Promise<unknown> => {
    const its = await boss.send('fetch', { id: file })
    return isRefusal(its) ? its.refused : its['revision']
  }

  it.each(names)('T13 %s does its work', async (name) => {
    const { input, gives, after, leaves, isPersonOnly } = examples[name],
      at = await scene(name),
      asked = await input(at),
      reply = await at.who.send(name, once(name, asked))
    if (isPersonOnly === true && door === 'MCP') {
      expect(reply).toMatchObject({ refused: 'not_allowed' })
      expect([await isListed(at, at.file), await revisionOf(at)]).toEqual([true, at.revision])
      return
    }
    expect(reply).toMatchObject(gives)
    expect(await after(at, good(reply), asked)).toEqual(leaves)
  })
  it.each(writes)('T21 %s sent twice counts once', async (name) => {
    const at = await scene(name),
      asked = once(name, await examples[name].input(at)),
      first = await at.who.send(name, asked),
      then = await revisionOf(at)
    expect(Schema.decodeUnknownSync(lasting)(await at.who.send(name, asked))).toEqual(
      Schema.decodeUnknownSync(lasting)(first),
    )
    expect(await revisionOf(at)).toBe(then)
  })
  it.each(writes)('A06 %s is refused to somebody who may only look, and nothing changes', async (name) => {
    const at = await scene(name, viewer),
      asked = once(name, await examples[name].input(at)),
      before = [await revisionOf(at), await shows(at)]
    expect(await at.who.send(name, asked)).toMatchObject({
      refused: name === 'merge' || (name === 'decide' && door === 'HTTP') ? 'not_found' : 'not_allowed',
    })
    expect([await revisionOf(at), await shows(at), await isListed(at, at.file)]).toEqual([...before, true])
  })
  it.each(['edit', 'restore', 'merge'] as const)(
    'A05 %s leaves alone what somebody else changed since',
    async (name) => {
      const at = await scene(name),
        asked = once(name, await examples[name].input(at))
      await at.boss.edit(at.file, [cell('A1', 77)])
      expect(await at.who.send(name, asked)).toMatchObject(
        name === 'merge' ? { status: 'needs_review' } : { refused: 'changed_since' },
      )
      expect(await shows(at)).toContain('"value":77')
    },
  )
})

describe.each(['HTTP', 'MCP'] as const)('what agents did over %s, as Agent Access hears it', (door) => {
  let its: RealOffice, acme: Company
  beforeAll(async () => {
    its = await realOffice()
    acme = await company(its.office, 'acme')
  }, 120_000)
  afterAll(async () => {
    await its.close()
  })
  const trace = '0191d3f0-7c1e-4b7a-9a52-3f1f6a0f2b11'
  const calls = async (who: Caller, name: string, input: Input): Promise<Input> => {
    const headers = {
        accept: 'application/json, text/event-stream',
        'x-kit-trace': trace,
        origin: its.origin,
        ...headersOf(who.key),
      },
      browser = new Browser(its.origin)
    if (door === 'HTTP') return Schema.decodeUnknownSync(Body)((await browser.post(`/v1/${name}`, input, headers)).json)
    const asked = { jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name, arguments: input } }
    return (
      Result.getOrUndefined(readAs(Said, (await browser.post('/mcp', asked, headers)).json))?.result
        .structuredContent ?? {}
    )
  }
  it('T06 reports each call of an agent once, with its outcome and ID, and never a title [cap:WORK-K1]', async () => {
    const { boss } = acme,
      { actions: told } = peopleOf(its.office),
      agent = await agentOf(boss),
      reader = await agentOf(boss, true),
      file = await boss.note('Secret plan', [])
    const edit = { id: file, baseRevision: numberIn(await boss.read(file)), edits: [cell('A1', 1)] }
    expect(told).toEqual([])
    await calls(agent, 'fetch', { id: file })
    await calls(agent, 'fetch', { id: 'Secret plan' })
    await calls(agent, 'edit', edit)
    await calls(reader, 'delete', { id: file, changeId: 'g1-delete' })
    await calls(agent, 'nothing', { id: file })
    const made = await calls(agent, 'create', { type: 'spreadsheet', title: 'Secret copy', changeId: 'g1-copy' })
    if (door === 'HTTP') await calls(boss, 'fetch', { id: file })
    expect(told.map(({ action, outcome, item }) => [action, outcome, item])).toEqual([
      ['fetch', 'ok', file],
      ['fetch', 'refused', null],
      ['edit', 'refused', file],
      ['delete', 'refused', file],
      ['create', 'ok', made['id']],
    ])
    const { person, organisation } = good(await its.office.settings.me(boss.key))
    for (const one of told) {
      expect(one).toMatchObject({ person: person.id, organization: organisation.id, trace })
      expect(one.ms).toBeGreaterThanOrEqual(0)
    }
    expect(JSON.stringify(told)).not.toContain('Secret')
  })
  it('T06 answers a finished call, and reports it, although Agent Access went away in the meantime [cap:WORK-K1]', async () => {
    const agent = await agentOf(acme.boss),
      people = peopleOf(its.office),
      { actions: told } = people,
      { keeper } = its.office.effect,
      work = keeper.work.bind(keeper)
    told.length = 0
    keeper.work = (open, first, run) =>
      Effect.tap(work(open, first, run), () =>
        Effect.sync(() => {
          people.away = true
        }),
      )
    try {
      const made = await calls(agent, 'create', { type: 'spreadsheet', title: 'Kept', changeId: 'g1-kept' })
      expect(told.map(({ action, outcome, item }) => [action, outcome, item])).toEqual([['create', 'ok', idIn(made)]])
    } finally {
      people.away = false
      keeper.work = work
    }
  })
  it('T06 says that nobody knows how a change ended when the database went away in between [cap:WORK-H1]', async () => {
    const agent = await agentOf(acme.boss),
      file = await acme.boss.note('Plan', []),
      { actions: told } = peopleOf(its.office)
    told.length = 0
    its.office.effect.keeper.work = () => Effect.die(new Error('The database went away'))
    await calls(agent, 'delete', { id: file, changeId: 'g1-gone' })
    await calls(agent, 'fetch', { id: file })
    expect(told.map(({ action, outcome }) => [action, outcome])).toEqual([
      ['delete', 'unconfirmed'],
      ['fetch', 'failed'],
    ])
  })
})
