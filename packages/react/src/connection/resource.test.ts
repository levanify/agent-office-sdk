import { Effect } from 'effect'
import { Lifetime } from '@office/draw/editor'
import { describe, expect, it } from 'vitest'
import { Failure } from './failure.ts'
import { Shelf, type Resource } from './resource.ts'
import { until } from './small-answer-cases.ts'
import { promised, fromPromise } from './page-runner.ts'

interface Listed {
  readonly names: readonly string[]
  readonly at?: ReadonlyMap<string, number>
}
class Folder {
  #now: Listed = { names: ['Budget'] }
  #asked = 0
  readonly shelf = new Shelf<Listed>(() => {
    this.#asked++
    return Effect.succeed({ ...this.#now, names: [...this.#now.names] })
  })
  get asked(): number {
    return this.#asked
  }
  become(now: Listed): void {
    this.#now = now
  }
}
const namesIn = (list: Resource<Listed>): readonly string[] => {
  const now = list.view()
  return now.state === 'ready' ? now.value.names : []
}
const shows = (list: Resource<Listed>, ...names: readonly string[]): Promise<void> =>
  until(() => namesIn(list).join() === names.join(), `it shows ${names.join()}`)
const watched = (list: Resource<Listed>, heard: () => void = () => undefined): Lifetime => {
  const life = new Lifetime()
  life.follow(list.subscribe, heard)
  return life
}

describe('what the page asks the server for, and how often', () => {
  it('G07 asks once for a folder that a person points at, presses and opens, and again when they come back', async () => {
    const folder = new Folder(),
      list = folder.shelf.of('f_1')
    folder.shelf.near('f_1')
    folder.shelf.near('f_1')
    const life = watched(list)
    await shows(list, 'Budget')
    expect(folder.asked).toBe(1)
    life.close()
    const again = watched(list)
    expect(folder.asked).toBe(2)
    again.close()
  })
  it('G07 asks again at the opening when something has changed since the person pointed at it', async () => {
    const folder = new Folder(),
      list = folder.shelf.of('f_1')
    folder.shelf.near('f_1')
    await shows(list, 'Budget')
    folder.become({ names: ['Budget', 'Notes'] })
    await promised(folder.shelf.refresh())
    const life = watched(list)
    await shows(list, 'Budget', 'Notes')
    expect(folder.asked).toBe(2)
    life.close()
  })
  it('G07 draws a list again only when the answer says something else', async () => {
    let drawn = 0
    const folder = new Folder(),
      list = folder.shelf.of('f_1'),
      life = watched(list, () => {
        drawn++
      })
    await shows(list, 'Budget')
    await promised(list.refresh)
    expect([folder.asked, drawn]).toEqual([2, 1])
    for (const now of [
      { names: ['Plan'] },
      { names: ['Plan'], at: new Map([['Plan', 1]]) },
      { names: ['Plan'], at: new Map([['Plan', 2]]) },
    ]) {
      folder.become(now)
      await promised(list.refresh)
    }
    expect(drawn).toBe(4)
    life.close()
  })
  it('G07 shows the first part of a long folder at once, and does not leave it at that when the rest cannot be had', async () => {
    const rest: ((end: 'comes' | 'fails') => void)[] = []
    const shelf = new Shelf<Listed>((_key, soon) => {
      soon({ names: ['A'] })
      return fromPromise(
        () =>
          new Promise((go, stop) => {
            rest.push((end) => {
              if (end === 'comes') go({ names: ['A', 'B'] })
              else stop(new Failure({ reason: 'offline', message: 'You are offline' }))
            })
          }),
      )
    })
    const list = shelf.of('f_1'),
      life = watched(list)
    expect(namesIn(list)).toEqual(['A'])
    rest[0]?.('fails')
    await until(() => list.view().state === 'failed', 'it says that the list is not whole')
    void promised(list.refresh)
    expect(namesIn(list)).toEqual(['A'])
    rest[1]?.('comes')
    await shows(list, 'A', 'B')
    life.close()
  })
})
