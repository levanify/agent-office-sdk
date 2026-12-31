import { Effect } from 'effect'
import { describe, expect, it } from 'vitest'
import type { NotTaken } from '@office/core'
import { Failure, offline } from './failure.ts'
import type { Finished } from './standing.ts'
import { pause, until } from './small-answer-cases.ts'
import { open, ready, same, shown, type, type Open } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'
import { promised } from './page-runner.ts'

interface Writing {
  readonly refused: readonly NotTaken[]
  readonly send: () => void
  readonly cancel: () => void
  readonly typed: (text: string) => void
}
function begin(file: Open, place: string, was = ''): Writing {
  let text = was,
    refused: readonly NotTaken[] = []
  const send = (): void => {
    refused = []
    draft.send([{ edit: 'write', key: place, value: Number(text) }], `Wrote ${text}`)
  }
  const draft = file.begin({
    place,
    was,
    finish: send,
    refused: (why) => {
      refused = [...refused, why]
    },
  })
  return {
    get refused() {
      return refused
    },
    send,
    cancel: draft.cancel,
    typed: (next) => {
      text = next
      draft.typed(next)
    },
  }
}
const whyOf = (end: Finished): string => (end.done ? '' : end.why)

describe('work that somebody has begun and not finished', () => {
  it('E03 judges an edit from the version that the person saw when they began', async () => {
    const server = new SmallServer(),
      ana = await open(server, 'ana'),
      ben = await open(server, 'ben')
    await Promise.all([ready(ana), ready(ben)])
    server.goAway('away')
    const writing = begin(ana, 'a', '1')
    writing.typed('7')
    server.comeBack()
    server.writeElsewhere('a', 9)
    await until(() => shown(ana, 'a') === 9, 'Ana sees the new number')
    writing.send()
    await until(() => writing.refused.length > 0, 'it is refused')
    expect([writing.refused[0]?.reason, ana.view().unfinished, ana.view().toAsk.length]).toEqual([
      'changed_since',
      1,
      0,
    ])
    await same(server, ana, ben)
    expect(shown(ben, 'a')).toBe(9)
    writing.cancel()
    expect(ana.view().unfinished).toBe(0)
    for (const f of [ana, ben]) f.close()
  })
  it('R02 counts a begun word as unfinished, and says it is done only when the server has it', async () => {
    const server = new SmallServer(() => 10),
      file = await open(server, 'ana')
    await ready(file)
    const writing = begin(file, 'a', '1')
    expect(file.view().unfinished).toBe(0)
    writing.typed('7')
    expect([file.view().unfinished, file.view().waiting]).toEqual([1, 0])
    expect(await promised(file.finish)).toEqual({ done: true })
    expect([server.changes.length, file.view().unfinished, file.view().waiting]).toEqual([1, 0, 0])
    await until(() => server.held.length === 0, 'the place is free')
    file.close()
  })
  it('R02 says at once why it cannot be finished, without a line and with a refused word', async () => {
    const server = new SmallServer(),
      file = await open(server, 'ana')
    await ready(file)
    server.goAway('away')
    const writing = begin(file, 'a', '1')
    writing.typed('7')
    expect(whyOf(await promised(file.finish))).toContain('cannot be reached')
    server.writeElsewhere('a', 9)
    server.comeBack()
    await until(() => writing.refused.length > 0, 'it is refused')
    expect(whyOf(await promised(file.finish))).toContain('could not be saved')
    writing.cancel()
    expect(await promised(file.finish)).toEqual({ done: true })
    file.close()
  })
  it('E08 undoes the edit that was the last one when the key was pressed', async () => {
    const server = new SmallServer(() => 15),
      file = await open(server, 'ana')
    await ready(file)
    type(file, 'a', 10)
    type(file, 'b', 20)
    const undone = file.undo()
    type(file, 'c', 30)
    await undone
    await same(server, file)
    expect(['a', 'b', 'c'].map((key) => shown(file, key))).toEqual([10, 2, 30])
    file.close()
  })
  it('E08 takes nothing else back when the edit it was meant for is refused', async () => {
    const server = new SmallServer(() => 5),
      file = await open(server, 'ana'),
      ben = await open(server, 'ben')
    await Promise.all([ready(file), ready(ben)])
    type(file, 'a', 10)
    await same(server, file, ben)
    begin(ben, 'b').typed('5')
    await until(() => server.held.includes('b'), 'Ben holds it')
    type(file, 'b', 20)
    await file.undo()
    await until(() => file.view().toAsk.length === 1, 'the second was refused')
    expect([shown(file, 'a'), shown(file, 'b'), file.view().canUndo]).toEqual([10, 2, true])
    for (const f of [file, ben]) f.close()
  })
  it('E04 is not stopped by its own lock when it undoes', async () => {
    const server = new SmallServer(),
      file = await open(server, 'ana')
    await ready(file)
    type(file, 'a', 10)
    await same(server, file)
    begin(file, 'a', '10').typed('11')
    await until(() => server.held.includes('a'), 'it is held')
    await file.undo()
    await until(() => shown(file, 'a') === 1, 'undone')
    expect(file.view().notices).toEqual([])
    file.close()
  })
  it('L01 counts an edit that the server does, and does not put it over a newer number', async () => {
    const server = new SmallServer(() => 10),
      file = await open(server, 'ana')
    await ready(file)
    file.edit([{ edit: 'quote', key: 'a', from: 'a_2' }], 'Linked a number')
    expect(file.view().waiting).toBe(1)
    server.writeElsewhere('a', 9)
    await until(() => file.view().waiting === 0, 'answered')
    expect(file.view().notices.map((n) => n.message)).toEqual([expect.stringContaining('Someone changed this')])
    await same(server, file)
    expect(shown(file, 'a')).toBe(9)
    file.close()
  })
  it('E05 does an edit of the server after the line is back, once and after the edits before it', async () => {
    const server = new SmallServer(),
      file = await open(server, 'ana')
    await ready(file)
    server.goAway('away')
    type(file, 'a', 5)
    file.edit([{ edit: 'quote', key: 'q', from: 'a_2' }], 'Linked a number')
    expect(file.view().waiting).toBe(2)
    server.comeBack()
    await until(() => file.view().waiting === 0, 'both are saved')
    await same(server, file)
    expect([shown(file, 'a'), shown(file, 'q'), server.changes.length]).toEqual([5, 77, 2])
    file.close()
  })
  it('E01 notices a change from another tab of the same person, and not its own', async () => {
    let marks = 0
    const server = new SmallServer(),
      here = await open(server, 'ana', {
        othersChanged: () => {
          marks++
        },
      }),
      there = await open(server, 'ana')
    await Promise.all([ready(here), ready(there)])
    type(here, 'a', 5)
    here.edit([{ edit: 'quote', key: 'q', from: 'a_2' }], 'Linked a number')
    await until(() => here.view().waiting === 0, 'saved')
    await same(server, here, there)
    expect(marks).toBe(0)
    type(there, 'b', 6)
    await same(server, here, there)
    expect(marks).toBe(1)
    for (const f of [here, there]) f.close()
  })
  it('P05 shows nothing to somebody whose role went down, and keeps the words they had typed', async () => {
    const kept: string[][] = [],
      server = new SmallServer()
    server.writeElsewhere('secret', 99)
    const file = await open(server, 'ana', {
      mayLess: (words) => {
        kept.push(words.map(({ text }) => text))
        file.close()
      },
    })
    await ready(file)
    begin(file, 'a', '1').typed('7')
    server.become('viewer')
    server.cut()
    await until(() => kept.length > 0, 'it hears of the new role')
    expect([kept, file.view().role]).toEqual([[['7']], 'editor'])
    const again = await open(server, 'ana')
    expect(shown(again, 'secret')).toBe(undefined)
    server.become('editor')
    server.cut()
    await until(() => shown(again, 'secret') === 99, 'it is loaded again when the role goes up')
    again.close()
  })
  it('P03 keeps only the typed words of a file that may not be seen any more', async () => {
    let told = 0
    const server = new SmallServer(),
      file = await open(server, 'ana', {
        endedFor: () => {
          told++
        },
      })
    await ready(file)
    begin(file, 'a', '1').typed('7')
    const finished = (async () => {
      await until(() => file.view().ended !== undefined, 'it ends')
      return promised(file.finish)
    })()
    server.closeAll('no_access')
    expect(await finished).toMatchObject({ done: false })
    const { kept, people, comments, sources, held, unfinished } = file.view()
    expect([
      kept.map(({ text }) => text),
      people.length,
      comments.length,
      sources.length,
      held.size,
      unfinished,
      told,
    ]).toEqual([['7'], 0, 0, 0, 0, 0, 1])
    file.forgetKept()
    expect(await promised(file.finish)).toEqual({ done: true })
  })
  it('P03 empties the page within two seconds of hearing that access has ended, also when nobody can be asked why', async () => {
    let told = 0,
      answering = true
    const server = new SmallServer(),
      file = await open(
        server,
        'ana',
        {
          endedFor: () => {
            told++
          },
        },
        Effect.suspend(() => (answering ? Effect.succeed('t') : Effect.fail(offline()))),
      )
    await ready(file)
    begin(file, 'a', '1').typed('7')
    answering = false
    server.closeAll('no_access')
    await until(() => file.view().ended !== undefined, 'the page is empty')
    const { ended, kept, people, comments, sources } = file.view()
    expect([ended, kept.map(({ text }) => text), people.length, comments.length, sources.length, told]).toEqual([
      'checking',
      ['7'],
      0,
      0,
      0,
      1,
    ])
    expect(file.edit([{ edit: 'write', key: 'a', value: 8 }], 'Wrote 8')?.refusal.refused).toBe('not_allowed')
    expect(whyOf(await promised(file.finish))).toContain('not saved')
    answering = true
    await until(() => file.view().ended === undefined, 'it was only the session, and the file is there again')
    await until(() => shown(file, 'a') === 7 && file.view().waiting === 0, 'what was typed is saved after all')
    expect([file.view().kept, server.changes.length, told]).toEqual([[], 1, 1])
    file.close()
  })
  it('U08 lets a person type on while the page signs in again, when only the session has ended', async () => {
    let told = 0,
      isOver = false
    const server = new SmallServer(),
      file = await open(
        server,
        'ana',
        {
          endedFor: () => {
            told++
          },
        },
        Effect.suspend(() =>
          isOver ? Effect.fail(new Failure({ reason: 'signed_out', message: 'Sign in again' })) : Effect.succeed('t'),
        ),
      )
    await ready(file)
    const draft = begin(file, 'a', '1')
    draft.typed('6')
    isOver = true
    server.closeAll('no_access')
    await until(() => file.view().line === 'offline', 'the session is over')
    draft.typed('7')
    isOver = false
    file.refresh()
    await until(() => file.view().line === 'connected', 'it is there again')
    await pause(1_600)
    expect([file.view().ended, file.view().unfinished, told]).toEqual([undefined, 1, 0])
    draft.send()
    await until(() => shown(file, 'a') === 7 && file.view().waiting === 0, 'everything that was typed is saved')
    file.close()
  })
  it('P03 takes a server that is busy or too slow for that, and not for the end of the access', async () => {
    for (const reason of ['again', 'too_many', 'took_too_long', 'server']) {
      let no: Failure | undefined
      const server = new SmallServer(),
        file = await open(
          server,
          'ana',
          {},
          Effect.suspend(() => (no === undefined ? Effect.succeed('t') : Effect.fail(no))),
        )
      await ready(file)
      no = new Failure({ reason, message: 'Not now' })
      server.cut()
      await until(() => file.view().line === 'offline', 'it is offline')
      await pause(300)
      expect([reason, file.view().ended]).toEqual([reason, undefined])
      no = undefined
      await ready(file)
      file.close()
    }
  })
  it('R02 ends every draft once, as a saved number or as words given back, whatever the line does', async () => {
    let seed = 23
    const random = (below: number): number => {
      seed = (seed * 1_103_515_245 + 12_345) % 2_147_483_648
      return (seed >> 8) % below
    }
    const play = async (): Promise<string | undefined> => {
      const server = new SmallServer(() => random(12)),
        files = await Promise.all(['ana', 'ben', 'cleo'].map((id) => open(server, id)))
      const all: { readonly value: number; readonly writing: Writing }[] = []
      let n = 100
      for (let step = 0; step < 40; step++) {
        const file = files[random(files.length)],
          what = random(16),
          last = all.at(-1 - random(3))
        if (file === undefined) continue
        if (what < 6) {
          const writing = begin(file, ['a', 'b', 'c'][random(3)] ?? 'a')
          writing.typed(String(++n))
          all.push({ value: n, writing })
        } else if (what < 10) last?.writing.send()
        else if (what === 10) void promised(file.finish)
        else if (what === 11) server.cut()
        else if (what === 12) server.forgetOld()
        else if (what === 13) server.hiccup()
        else if (what === 14) void file.undo()
        await pause(random(15))
      }
      for (const file of files) void promised(file.finish)
      await same(server, ...files)
      await until(() => server.held.length === 0, 'no place is held')
      const saved = server.changes.filter((c) => c.undoes.length === 0).map((c) => JSON.stringify(c.recorded.edits))
      const wrong = all
        .filter(
          ({ value, writing }) =>
            saved.filter((text) => text.includes(`"value":${value}`)).length + (writing.refused.length > 0 ? 1 : 0) !==
            1,
        )
        .map(({ value }) => value)
      for (const { writing } of all) writing.cancel()
      const left = files.map((f) => f.view().unfinished + f.view().waiting)
      for (const f of files) f.close()
      return wrong.length > 0 || left.some((count) => count !== 0)
        ? `${wrong.join()} of ${all.length}, left ${left.join()}`
        : undefined
    }
    const results = await Promise.all(Array.from({ length: 60 }, play))
    expect(results.filter((r) => r !== undefined)).toEqual([])
  })
})
