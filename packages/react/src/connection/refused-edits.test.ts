import { describe, expect, it } from 'vitest'
import { pause, until } from './small-answer-cases.ts'
import { open, ready, same, shown, type } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'

describe('what follows a refused edit', () => {
  it('E16 refuses every quick edit that builds on the refused one, keeps the others, and brings none of the refused back with undo or redo', async () => {
    const server = new SmallServer(() => 10),
      ana = await open(server, 'ana')
    await ready(ana)
    server.writeElsewhere('a', 20)
    for (const [key, value] of [
      ['a', 7],
      ['a', 8],
      ['b', 9],
    ] as const)
      type(ana, key, value)
    expect([shown(ana, 'a'), shown(ana, 'b'), ana.view().waiting]).toEqual([8, 9, 3])
    const back = [ana.undo(), ana.undo()]
    await Promise.all(back)
    await same(server, ana)
    expect([shown(ana, 'a'), shown(ana, 'b')]).toEqual([20, 2])
    expect(ana.view().toAsk.map((l) => l.says)).toEqual(['Wrote 7 in a', 'Wrote 8 in a'])
    expect([ana.view().canUndo, ana.view().canRedo]).toEqual([false, true])
    await ana.redo()
    await same(server, ana)
    expect([shown(ana, 'a'), shown(ana, 'b')]).toEqual([20, 9])
    expect([ana.view().canUndo, ana.view().canRedo]).toEqual([true, false])
    await ana.redo()
    await same(server, ana)
    expect(server.changes.map((c) => c.by)).toEqual(['x', 'ana', 'ana', 'ana'])
    ana.close()
  })
  it('E16 never writes over what somebody else wrote because the edit before it was not refused yet', async () => {
    const overwritten: number[] = []
    for (let late = 0; late <= 40; late += 2) {
      const server = new SmallServer(() => 10),
        ana = await open(server, 'ana')
      await ready(ana)
      server.writeElsewhere('a', 20)
      type(ana, 'a', 7)
      await pause(late)
      if (shown(ana, 'a') === 7) {
        type(ana, 'a', 8)
        type(ana, 'a', 9)
      }
      await until(() => ana.view().waiting === 0, 'all answered')
      await same(server, ana)
      if (shown(ana, 'a') !== 20) overwritten.push(late)
      ana.close()
    }
    expect(overwritten).toEqual([])
  })
})
