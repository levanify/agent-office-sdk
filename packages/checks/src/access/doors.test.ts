import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { actions, atLeast } from '@office/core'
import { Schema } from 'effect'
import { Browser, type Page } from '../server/browser.ts'
import type { Caller } from '../server/test-office.ts'
import { coveredByActions, reading, routes, writing, type Own, type Sent } from './door-cases.ts'
import type { MarkedFiles } from './marked-files.ts'
import { everyWord, wordsIn } from './marked-words.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'
import { crowd, type AtTheDoor, type Crowd } from './people-at-the-door.ts'
import { headersOf } from '../server/test-office.ts'

type Input = Readonly<Record<string, unknown>>
const lasting = /\b(w|f|a|d|p|i|m|h|q|up|e|ek|uk|k)_[0-9A-Za-z]{20,}/g,
  names = Object.keys(actions)
const guessed = (text: string): string =>
  text.replace(lasting, (id) => `${id.slice(0, id.indexOf('_') + 1)}${'z'.repeat(id.length - id.indexOf('_') - 1)}`)
const guessedFiles = (files: MarkedFiles): MarkedFiles => {
  const of = (list: readonly string[]): readonly string[] => list.map(guessed)
  return {
    ...files,
    workspace: guessed(files.workspace),
    folder: guessed(files.folder),
    book: guessed(files.book),
    deck: guessed(files.deck),
    report: guessed(files.report),
    all: of(files.all),
    sheet: 'qxnowherezv',
    changes: of(files.changes),
    request: guessed(files.request),
    draft: guessed(files.draft),
    items: of(files.items),
    approval: guessed(files.approval),
    comment: guessed(files.comment),
    source: guessed(files.source),
    upload: guessed(files.upload),
    uploadAddress: guessed(files.uploadAddress),
    download: guessed(files.download),
  }
}
const plain = (text: string): string =>
  guessed(text)
    .replace(/"(request|seen|uploadId|url|ticket|expires|arrival)":"[^"]*"/g, '"$1":""')
    .replace(/"used":\d+/g, '"used":0')
    .replace(/qxsheetzv/g, 'qxnowherezv')
    .replace(/"client_id":"c_\w+","client_id_issued_at":\d+/, '')

describe('every door, tried with the IDs of files that somebody may not open', () => {
  let its: RealOffice, all: Crowd, owns: ReadonlyMap<string, Own>
  beforeAll(async () => {
    its = await realOffice()
    all = await crowd(its)
    const own = async ({ name, who }: AtTheDoor): Promise<readonly [string, Own] | undefined> => {
      const made =
        who === undefined
          ? undefined
          : await who.send('create', { type: 'spreadsheet', title: 'Own', changeId: who.changeId() })
      return made === undefined || ('refused' in made && made.refused !== undefined)
        ? undefined
        : [name, await lookAt(who, made)]
    }
    const lookAt = async (who: Caller | undefined, made: object): Promise<Own> => {
      const { id, request, seen } = Schema.decodeUnknownSync(
          Schema.Struct({ id: Schema.String, request: Schema.String, seen: Schema.String }),
        )(made),
        key = who?.key ?? ''
      const { myFiles } = Schema.decodeUnknownSync(Schema.Struct({ myFiles: Schema.String }))(
        (await new Browser(its.origin).get('/v1/me', headersOf(key))).json,
      )
      return { file: id, workspace: myFiles, request, seen }
    }
    owns = new Map((await Promise.all([...all.insiders, ...all.outsiders].map(own))).filter((x) => x !== undefined))
  }, 600_000)
  afterAll(async () => {
    await its.close()
  })
  const ownOf = ({ name }: AtTheDoor): Own =>
    owns.get(name) ?? {
      file: `a_${'y'.repeat(22)}`,
      workspace: `w_${'y'.repeat(22)}`,
      request: `q_${'y'.repeat(22)}`,
      seen: `q_${'y'.repeat(22)}.1`,
    }
  const headers = ({ who }: AtTheDoor): Readonly<Record<string, string>> => (who === undefined ? {} : who.shows)
  const asks = async (who: AtTheDoor, { method, path, body, form }: Sent): Promise<Page> => {
    its.clock.passes(1_000)
    return new Browser(its.origin).send(
      method,
      path,
      form === undefined
        ? typeof body === 'string'
          ? new TextEncoder().encode(body)
          : body
        : new URLSearchParams(form),
      headers(who),
    )
  }
  const act = (who: AtTheDoor, name: string, input: Input): Promise<Page> =>
    asks(who, {
      method: 'POST',
      path: `/v1/${name}`,
      body: name in reading ? input : { changeId: `g1-${crypto.randomUUID()}`, ...input },
    })
  const inputsFor = (files: MarkedFiles, own: Own): readonly (readonly [string, Input])[] => [
    ...Object.entries(reading).flatMap(([name, make]) => make(files, own).map((i) => [name, i] as const)),
    ...Object.entries(writing).flatMap(([name, make]) => make(files, own).map((i) => [name, i] as const)),
  ]

  it('P04 has a try for every route of the server and for every action, so that a new one cannot be forgotten [cap:SH-72]', () => {
    const known = its.office.http.routes.filter((r) => r.path !== '/*').map((r) => `${r.method} ${r.path}`)
    expect([...new Set(known)].filter((r) => r !== coveredByActions && !(r in routes))).toEqual([])
    expect(Object.keys(routes).filter((r) => !known.includes(r))).toEqual([])
    expect(names.filter((n) => !(n in reading) && !(n in writing))).toEqual([])
  })
  it('P04 gives nobody without access one word of a file, and answers as if its ID had never existed [cap:SH-72]', async () => {
    const wrong: unknown[] = []
    let tried = 0
    const tries = async (who: AtTheDoor): Promise<void> => {
      const own = ownOf(who),
        real = inputsFor(all.files, own),
        made = inputsFor(guessedFiles(all.files), own)
      for (const [i, [name, input]] of real.entries()) {
        const there = await act(who, name, input),
          not = await act(who, name, made[i]?.[1] ?? {})
        tried++
        if (
          wordsIn(there.text).length > 0 &&
          JSON.stringify(wordsIn(there.text)) !== JSON.stringify(wordsIn(JSON.stringify(input)))
        )
          wrong.push([who.name, name, input, 'words', wordsIn(there.text)])
        if (there.status !== not.status || plain(there.text) !== plain(not.text))
          wrong.push([
            who.name,
            name,
            input,
            there.status,
            plain(there.text).slice(0, 200),
            not.status,
            plain(not.text).slice(0, 200),
          ])
      }
      for (const [route, make] of Object.entries(routes)) {
        const fakes = make(guessedFiles(all.files))
        for (const [i, sent] of make(all.files).entries()) {
          const there = await asks(who, sent),
            fake = fakes[i],
            not = fake === undefined ? there : await asks(who, fake)
          tried++
          if (wordsIn(there.text + JSON.stringify([...there.headers])).length > 0)
            wrong.push([who.name, route, sent, wordsIn(there.text)])
          if (there.status !== not.status || plain(there.text) !== plain(not.text))
            wrong.push([
              who.name,
              route,
              sent.path,
              there.status,
              plain(there.text).slice(0, 200),
              not.status,
              plain(not.text).slice(0, 200),
            ])
        }
      }
    }
    await Promise.all(all.outsiders.map(tries))
    expect(wrong).toEqual([])
    expect(tried).toBeGreaterThan(3_000)
    expect(its.noted).toEqual([])
  }, 600_000)
  it('P05 shows a viewer and a commenter only what their role may see, at every door', async () => {
    const wrong: unknown[] = []
    const looks = async (who: AtTheDoor): Promise<void> => {
      const may = who.may ?? 'viewer',
        beyond = new Set(everyWord.filter((w) => !atLeast(may, w.least)).map((w) => w.word)),
        look = (what: unknown, text: string, asked = ''): void => {
          const found = wordsIn(text).filter((w) => beyond.has(w) && !asked.includes(w))
          if (found.length > 0) wrong.push([who.name, what, found])
        }
      for (const [name, input] of Object.entries(reading).flatMap(([n, make]) =>
        make(all.files, ownOf(who)).map((i) => [n, i] as const),
      ))
        look([name, input], (await act(who, name, input)).text, JSON.stringify(input))
      for (const [route, make] of Object.entries(routes))
        for (const sent of make(all.files))
          if (sent.method === 'GET' || may === 'viewer') look([route, sent.path], (await asks(who, sent)).text)
      if (may === 'viewer')
        for (const [name, input] of Object.entries(writing).flatMap(([n, make]) =>
          make(all.files, ownOf(who)).map((i) => [n, i] as const),
        ))
          if (name !== 'create') look([name, input], (await act(who, name, input)).text, JSON.stringify(input))
    }
    await Promise.all(all.insiders.map(looks))
    expect(wrong).toEqual([])
  }, 600_000)
})
