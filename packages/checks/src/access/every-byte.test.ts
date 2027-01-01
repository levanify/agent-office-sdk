import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { actions, atLeast, isRefusal, type Role } from '@office/core'
import { Schema } from 'effect'
import { overMcp } from '../server/over-mcp.ts'
import { principalOf, Caller, good, idIn, listIn } from '../server/test-office.ts'
import { reading, writing } from './door-cases.ts'
import { bytesAt, sharesWith, takesFrom } from './marked-files.ts'
import { everyWord, wordsIn } from './marked-words.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'
import { crowd, type Crowd } from './people-at-the-door.ts'
import { wordsInBytes } from './words-in-bytes.ts'

const ActionNames = Schema.Literals([
  'search',
  'fetch',
  'download',
  'open',
  'upload',
  'create',
  'edit',
  'undo',
  'restore',
  'merge',
  'share',
  'delete',
  'decide',
  'session',
])
const lasting = /\b(w|f|a|d|p|i|m|h|q|up|e|ek|uk|k)_[0-9A-Za-z]{20,}(\.\d+)?/g
describe('every byte that leaves the server', () => {
  let its: RealOffice, all: Crowd
  beforeAll(async () => {
    its = await realOffice()
    all = await crowd(its)
  }, 600_000)
  afterAll(async () => {
    await its.close()
  })
  const beyond = (role: Role): readonly string[] => everyWord.filter((w) => !atLeast(role, w.least)).map((w) => w.word)
  const snapshotOf = async (who: Caller, id: string): Promise<Uint8Array> =>
    new Uint8Array(await (await fetch(`${its.origin}/v1/files/${id}/snapshot`, { headers: who.shows })).arrayBuffer())
  const everythingOf = async (who: Caller, id: string): Promise<readonly string[]> => {
    const found: string[] = [...wordsInBytes(await snapshotOf(who, id), 'snapshot')]
    for (const wish of [
      { format: 'office' },
      { format: 'office', numbersOnly: true },
      { format: 'pdf' },
      { format: 'csv' },
      { format: 'png' },
      { format: 'original' },
    ]) {
      its.clock.passes(2_000)
      const reply = await who.send('download', { id, ...wish })
      if (!isRefusal(reply)) found.push(...wordsInBytes(await bytesAt(reply), JSON.stringify(wish)))
    }
    return found
  }
  it('P08 P12 holds nothing beyond the role of a viewer or a commenter, also inside charts, in copies they made, and in what the browser gets', async () => {
    const {
        files: { all: ids },
        people: { vic, com },
        acme: { boss },
      } = all,
      wrong: unknown[] = []
    let seen = 0
    for (const [who, role] of [
      [vic, 'viewer'],
      [com, 'commenter'],
    ] as const) {
      const hidden = beyond(role)
      for (const id of ids) {
        const copied = await who.send('create', {
            type: idType(id, all),
            title: 'Mine',
            from: id,
            changeId: who.changeId(),
          }),
          places = [id, ...(isRefusal(copied) ? [] : [idIn(copied)])]
        for (const place of places) {
          const words = await everythingOf(who, place)
          seen += words.length
          wrong.push(...words.filter((w) => hidden.some((h) => w.endsWith(h))))
        }
      }
    }
    expect(wrong).toEqual([])
    expect(seen).toBeGreaterThan(50)
    const full = await everythingOf(boss, all.files.book)
    expect(full.length).toBeGreaterThan(10)
  }, 600_000)
  it('P04 finds nothing hidden in any spelling, and says nothing about how much there is', async () => {
    const {
      people: { vic, otto },
      rival: { boss: stranger },
    } = all
    for (const [who, hidden] of [
      [vic, beyond('viewer')],
      [otto, everyWord.map((w) => w.word)],
      [stranger, everyWord.map((w) => w.word)],
    ] as const)
      for (const word of hidden) {
        for (const query of [
          word,
          word.toUpperCase(),
          word.slice(0, -2),
          `"${word}"`,
          `${word.slice(0, 6)}x${word.slice(6)}`,
          `${word} OR budget`,
          `${word}:*`,
        ]) {
          its.clock.passes(1_000)
          const reply = await who.send('search', { query })
          expect(
            wordsIn(JSON.stringify(isRefusal(reply) ? reply : { ...reply, query: '' })).filter((w) =>
              hidden.includes(w),
            ),
            query,
          ).toEqual([])
        }
      }
  }, 600_000)
  it('P04 P06 answers an agent over MCP about files of others as if they did not exist, with every action', async () => {
    const saidBy = async (call: Promise<unknown>): Promise<unknown> => {
      const [its] = await Promise.allSettled([call])
      return its.status === 'fulfilled' ? its.value : String(its.reason)
    }
    const guessed = (text: string): string =>
        text.replace(
          lasting,
          (id) => `${id.slice(0, id.indexOf('_') + 1)}${'z'.repeat(22)}${/\.\d+$/.exec(id)?.[0] ?? ''}`,
        ),
      wrong: unknown[] = []
    await Promise.all(
      ['otto', 'rival', 'gone'].map(async (name) => {
        const agent = overMcp(new Caller(its.office, all.mcp[name] ?? ''), its.origin),
          made = await agent.do('create', { type: 'spreadsheet', title: 'Own' }),
          own = {
            file: idIn(made),
            workspace: `w_${'y'.repeat(22)}`,
            request: idIn(made, 'request'),
            seen: idIn(made, 'seen'),
          }
        for (const [action, make] of Object.entries({ ...reading, ...writing }))
          for (const input of make(all.files, own)) {
            its.clock.passes(1_000)
            const keeps = { request: own.request, seen: [own.seen] },
              whole = {
                ...('changeId' in actions[Schema.decodeUnknownSync(ActionNames)(action)].input.fields
                  ? { changeId: agent.changeId() }
                  : {}),
                ...input,
              }
            const text = JSON.stringify({ ...whole, request: undefined, seen: undefined }).replaceAll(own.file, 'OWN'),
              fake: Readonly<Record<string, unknown>> = Schema.decodeUnknownSync(
                Schema.Record(Schema.String, Schema.Unknown),
              )(JSON.parse(guessed(text).replaceAll('OWN', own.file)))
            const there = await saidBy(agent.send(Schema.decodeUnknownSync(ActionNames)(action), whole)),
              not = await saidBy(
                agent.send(Schema.decodeUnknownSync(ActionNames)(action), {
                  ...fake,
                  ...('request' in whole ? keeps : {}),
                  ...('changeId' in whole ? { changeId: agent.changeId() } : {}),
                }),
              )
            const said = JSON.stringify(there),
              words = wordsIn(said).filter((w) => !JSON.stringify(input).includes(w))
            if (words.length > 0) wrong.push([name, action, input, words])
            if (isRefusal(there) !== isRefusal(not))
              wrong.push([name, action, input, said.slice(0, 200), JSON.stringify(not).slice(0, 200)])
          }
      }),
    )
    expect(wrong).toEqual([])
  }, 600_000)
  it('P04 P06 refuses a link that was handed out once the person has lost the file, and gives it to nobody else', async () => {
    const {
        acme,
        people: { otto },
        files: { book },
      } = all,
      ids = listIn(await acme.boss.do('search', {}), 'results', Schema.Struct({ id: Schema.String }))
    expect(ids.length).toBeGreaterThan(0)
    await sharesWith(acme.boss, book, await principalOf(otto), 'viewer')
    const link = idIn(good(await otto.send('download', { id: book, format: 'office' })), 'url'),
      other = idIn(good(await otto.send('download', { id: book, format: 'csv' })), 'url')
    expect((await fetch(link.replace('ek_', 'ek_0'))).status).toBe(404)
    await takesFrom(acme.boss, book, await principalOf(otto))
    const late = [await fetch(link), await fetch(other)]
    expect(late.map((a) => a.status)).toEqual([404, 404])
    expect(wordsIn((await late[0]?.text()) ?? '')).toEqual([])
  }, 600_000)
})
const idType = (id: string, { files }: Crowd): string =>
  id === files.deck ? 'deck' : id === files.report ? 'document' : 'spreadsheet'
