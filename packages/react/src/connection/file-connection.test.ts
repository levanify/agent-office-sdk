import { describe, expect, it } from 'vitest'
import type { Draft } from '@office/core'
import { BusyDoor } from './busy-door-cases.ts'
import { pause, until } from './small-answer-cases.ts'
import { open, ready, same, shown, type, type Open } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'

const holding = (file: Open, place: string): Draft =>
  file.begin({ place, was: '', finish: () => undefined, refused: () => undefined })

describe('a file in the browser', () => {
  it('E01 shows everyone the same file, through lost lines, repeated messages and forgotten history', async () => {
    let seed = 11
    const random = (below: number): number => {
      seed = (seed * 1_103_515_245 + 12_345) % 2_147_483_648
      return (seed >> 8) % below
    }
    const play = async (): Promise<string | undefined> => {
      const server = new SmallServer(() => random(12)),
        files = await Promise.all(['ana', 'ben', 'cleo'].map((id) => open(server, id)))
      const made: string[] = []
      let n = 100
      for (let step = 0; step < 40; step++) {
        const file = files[random(files.length)],
          what = random(20)
        if (file === undefined) continue
        if (what < 8) type(file, ['a', 'b', 'c'][random(3)] ?? 'a', ++n)
        else if (what < 13) {
          file.edit([{ edit: 'append', value: ++n }], `Line ${n}`)
          made.push(String(n))
        } else if (what === 13) server.cut()
        else if (what === 14) server.forgetOld()
        else if (what === 15) {
          server.forgetOld()
          server.cut()
        } else if (what === 16) server.hiccup()
        await pause(random(15))
      }
      await same(server, ...files)
      const values = [...(files[0]?.view().reader.values.values() ?? [])].map(String),
        lost = files.flatMap((f) => f.view().toAsk).map((l) => l.says)
      const wrong = made.filter(
        (value) =>
          values.filter((v) => v === value).length + lost.filter((says) => says === `Line ${value}`).length !== 1,
      )
      const ids = server.changes.map((c) => c.changeId)
      for (const f of files) f.close()
      return wrong.length > 0 || new Set(ids).size !== ids.length ? `${wrong.join()} of ${made.length}` : undefined
    }
    const results = await Promise.all(Array.from({ length: 60 }, play))
    expect(results.filter((r) => r !== undefined)).toEqual([])
  })
  it('E02 shows the last thing typed, undoes step by step and redoes', async () => {
    const server = new SmallServer(() => 15),
      file = await open(server, 'ana')
    await ready(file)
    type(file, 'a', 7)
    type(file, 'a', 9)
    expect(shown(file, 'a')).toBe(9)
    expect(file.view().waiting).toBe(2)
    const twice = [file.undo(), file.undo()]
    await Promise.all(twice)
    await until(() => shown(file, 'a') === 1, 'both undone')
    expect(file.view().canUndo).toBe(false)
    await file.redo()
    await until(() => shown(file, 'a') === 7, 'one redone')
    await file.redo()
    await until(() => shown(file, 'a') === 9, 'both redone')
    await file.undo()
    await until(() => shown(file, 'a') === 7, 'undone again')
    type(file, 'b', 5)
    expect(file.view().canRedo).toBe(false)
    await same(server, file)
    expect(shown(file, 'b')).toBe(5)
    file.close()
  })
  it('E05 keeps what was typed without a line, sends it once, and gives back what was refused', async () => {
    const server = new SmallServer(),
      ana = await open(server, 'ana'),
      ben = await open(server, 'ben')
    await Promise.all([ready(ana), ready(ben)])
    server.goAway('away')
    type(ana, 'a', 50)
    ana.edit([{ edit: 'append', value: 51 }], 'Added 51')
    expect(shown(ana, 'a')).toBe(50)
    expect(ana.view().connected).toBe(false)
    expect(ana.view().line).toBe('offline')
    expect(ana.view().waiting).toBe(2)
    server.comeBack()
    await ready(ben)
    await ready(ana)
    await same(server, ana, ben)
    expect(server.changes.length).toBe(2)
    const held = holding(ana, 'b')
    await until(() => ben.view().held.get('b')?.name === 'ana', 'Ben sees who is typing')
    type(ben, 'b', 60)
    await until(() => ben.view().toAsk.length === 1, 'the edit came back')
    expect(shown(ben, 'b')).toBe(2)
    expect(ben.view().toAsk[0]?.says).toBe('Wrote 60 in b')
    expect(ben.view().lost, 'the editor does not ask as well').toEqual([])
    const [lost] = ben.view().toAsk
    held.cancel()
    await until(() => ben.view().held.size === 0, 'Ben may type')
    expect(lost === undefined ? undefined : ben.typeAgain(lost)).toBe(undefined)
    expect(ben.view().toAsk).toEqual([])
    await same(server, ana, ben)
    expect(shown(ana, 'b')).toBe(60)
    ana.close()
    ben.close()
  })
  it('E04 says who holds a place, and asks for it again after the line was lost', async () => {
    const server = new SmallServer(),
      ana = await open(server, 'ana'),
      ben = await open(server, 'ben')
    await Promise.all([ready(ana), ready(ben)])
    const refused: (string | undefined)[] = []
    holding(ana, 'a')
    await until(() => server.held.includes('a'), 'Ana holds it')
    const draft = ben.begin({
      place: 'a',
      was: '',
      finish: () => undefined,
      refused: ({ reason, by }) => {
        refused.push(reason, by?.name)
      },
    })
    draft.typed('1')
    await until(() => refused.length > 0, 'Ben is told')
    expect(refused).toEqual(['locked', 'ana'])
    draft.cancel()
    server.cut()
    await ready(ben)
    await ready(ana)
    await until(() => ben.view().held.get('a')?.name === 'ana', 'the place is held again')
    ana.close()
    await until(() => ben.view().people.length === 0, 'Ana has gone')
    holding(ben, 'a')
    await until(() => server.held.includes('a'), 'Ben holds it')
    ben.close()
  })
  it('E15 keeps the typed text when the file moves to another server or comes back from a backup', async () => {
    const server = new SmallServer(() => 5),
      file = await open(server, 'ana')
    await ready(file)
    for (const why of ['moved', 'restored', 'maintenance'] as const) {
      type(file, 'a', server.changes.length + 200)
      server.closeAll(why)
      type(file, 'b', server.changes.length + 300)
      if (why === 'maintenance') await until(() => file.view().line === 'maintenance', 'it says why')
      await until(() => file.view().connected && file.view().waiting === 0, 'saved after all')
    }
    await same(server, file)
    expect(server.changes.length).toBe(6)
    expect(file.view().toAsk).toEqual([])
    file.close()
  })
  it('E01 misses nothing that happens while the file is loaded again', async () => {
    const server = new SmallServer(() => 10),
      file = await open(server, 'ana')
    await ready(file)
    server.cut()
    server.workElsewhere(8_000)
    server.forgetOld()
    server.workWhileItLoads()
    type(file, 'b', 32)
    await until(() => shown(file, 'x9000') === 9_000, 'the late work is here')
    expect(shown(file, 'x8000')).toBe(8_000)
    await same(server, file)
    file.close()
  })
  it('E01 notices a line that says nothing any more', async () => {
    let deaf = false
    const server = new SmallServer(
        () => 1,
        () => deaf,
      ),
      file = await open(server, 'ana')
    await ready(file)
    deaf = true
    type(file, 'a', 5)
    await until(() => !file.view().connected, 'the line is given up')
    expect(shown(file, 'a')).toBe(5)
    deaf = false
    await same(server, file)
    expect(server.changes.length).toBe(1)
    file.close()
  })
  it('P03 ends at once when access ends, and P05 a viewer changes nothing', async () => {
    const server = new SmallServer(),
      file = await open(server, 'ana')
    await ready(file)
    server.closeAll('no_access')
    await until(() => file.view().ended === 'no_access', 'it has ended')
    expect(file.edit([{ edit: 'write', key: 'a', value: 1 }], '')?.refusal.refused).toBe('not_allowed')
    await until(() => server.lines === 0, 'nothing is left open')
    const looking = new SmallServer()
    looking.become('viewer')
    const viewer = await open(looking, 'vic')
    await ready(viewer)
    expect(viewer.edit([{ edit: 'write', key: 'a', value: 5 }], '')?.refusal.refused).toBe('not_allowed')
    expect(shown(viewer, 'a')).toBe(1)
    viewer.close()
  })
  it('T06 E15 gives back what was typed when the server says that the file is too large to change [cap:WORK-L1]', async () => {
    const server = new SmallServer(),
      door = new BusyDoor(server, 'ana'),
      file = await open(server, 'ana', { wire: door.wire })
    await ready(file)
    type(file, 'a', 5)
    door.say({ kind: 'closed', why: 'no_access', tooLarge: true })
    await until(() => file.view().ended !== undefined, 'it has ended')
    expect(file.view()).toMatchObject({ ended: 'unreadable', isTooLarge: true })
    expect(file.view().kept).toHaveLength(1)
    expect(file.edit([{ edit: 'write', key: 'a', value: 1 }], '')?.refusal.refused).toBe('not_allowed')
  })
  it('E08 does not undo over the work of someone else', async () => {
    const led: string[] = [],
      server = new SmallServer(),
      ana = await open(server, 'ana', {
        toReview: (address) => {
          led.push(address)
        },
      }),
      ben = await open(server, 'ben')
    await Promise.all([ready(ana), ready(ben)])
    type(ana, 'a', 5)
    await same(server, ana, ben)
    type(ben, 'a', 6)
    await same(server, ana, ben)
    await ana.undo()
    expect(shown(ana, 'a')).toBe(6)
    expect(led.length).toBe(1)
    expect(ana.view().canRedo).toBe(false)
    ana.close()
    ben.close()
  })
  it('L01 lets the server do an edit that needs another file', async () => {
    const server = new SmallServer(),
      file = await open(server, 'ana')
    await ready(file)
    expect(file.edit([{ edit: 'quote', key: 'q', from: 'a_2' }], 'Linked a number')).toBe(undefined)
    await until(() => shown(file, 'q') === 77, 'the number arrived')
    await until(() => file.view().canUndo, 'it is a step of this person')
    await file.undo()
    await until(() => shown(file, 'q') === undefined, 'and can be undone')
    file.close()
  })
  it('T06 L01 asks the server again by itself when it says that it has no memory at the moment [cap:WORK-L1]', async () => {
    const server = new SmallServer(),
      file = await open(server, 'ana')
    await ready(file)
    server.answerOnly([503, 'again'])
    expect(file.edit([{ edit: 'quote', key: 'q', from: 'a_2' }], 'Linked a number')).toBe(undefined)
    await pause(6_000)
    expect([file.view().kept, shown(file, 'q')]).toEqual([[], undefined])
    server.answerOnly(undefined)
    await until(() => shown(file, 'q') === 77, 'the number arrived')
    expect(server.changes).toHaveLength(1)
    file.close()
  })
  it('T06 L01 saves an edit once although the server saved it and then asked six times to try again [cap:WORK-L1]', async () => {
    const server = new SmallServer(),
      door = new BusyDoor(server, 'ana', 6),
      file = await open(server, 'ana', { wire: door.wire })
    await ready(file)
    expect(file.edit([{ edit: 'quote', key: 'q', from: 'a_2' }], 'Linked a number')).toBe(undefined)
    await until(() => door.timesAsked === 7, 'it was asked until it said yes')
    await until(() => shown(file, 'q') === 77, 'the number arrived')
    await pause(500)
    expect([door.timesAsked, server.changes.length, file.view().kept]).toEqual([7, 1, []])
    file.close()
  })
  it('U01 C01 tells the chat where the chosen place is now, after another person moved it', async () => {
    const server = new SmallServer(),
      places: string[] = [],
      ana = await open(server, 'ana', {
        placed: (place) => {
          places.push(place)
        },
      }),
      ben = await open(server, 'ben')
    await Promise.all([ready(ana), ready(ben)])
    ana.here('line b')
    type(ben, 'aa', 5)
    await same(server, ana, ben)
    expect(places).toEqual(['line 2', 'line 3'])
    ana.close()
    ben.close()
  })
  it('R06 leaves nothing behind after 40 files', async () => {
    const server = new SmallServer()
    for (let i = 0; i < 40; i++) {
      const file = await open(server, 'ana')
      if (i % 2 === 0) await ready(file)
      if (i % 3 === 0) type(file, 'a', i)
      file.close()
    }
    await pause(400)
    expect(server.lines).toBe(0)
  })
})
