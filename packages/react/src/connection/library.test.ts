import { Lifetime } from '@office/draw/editor'
import { Effect, Schema } from 'effect'
import { expect, it } from 'vitest'
import { Calls } from './calls.ts'
import type { Asked, Door } from './door.ts'
import { Library } from './library.ts'
import { promised } from './page-runner.ts'
import { Scope } from './resource.ts'
import { answer, replies } from './small-answer-cases.ts'
import { Wire } from './wire.ts'

const Which = Schema.Struct({ id: Schema.String })
const inside: ReadonlyMap<string, readonly object[]> = new Map([
  ['w_1', [{ id: 'f_1', type: 'folder', title: 'Plans' }]],
  ['f_1', [{ id: 'a_1', type: 'document', title: 'Plan' }]],
])
function shelves() {
  const life = new Lifetime(),
    made: string[] = [],
    broken = new Set<string>()
  const items = ({ body }: Asked) => {
    const { id } = Schema.decodeUnknownSync(Which)(JSON.parse(String(body)))
    return broken.has(id)
      ? answer(500, '{"error":{"message":"The server had a problem"}}')
      : replies({ id, type: 'folder', what: 'items', revision: 1, items: inside.get(id) ?? [] })
  }
  const door: Door = {
    ask: (asked) =>
      Effect.sync(() => {
        if (asked.path === '/v1/search')
          return replies({ results: [{ id: 'w_1', type: 'workspace', title: 'Ours', in: '', place: '', text: '' }] })
        if (asked.path === '/v1/fetch') return items(asked)
        made.push(asked.path)
        return replies({ status: 'done', id: 'a_2', type: 'document', in: 'w_1', existed: false, revision: 1 })
      }),
    dial: () => ({ send: () => undefined, close: () => undefined }),
    whenBack: () => () => undefined,
  }
  const wire = new Wire(door, new Calls(door, life, () => undefined), Effect.succeed('t'))
  return { life, made, broken, library: new Library(wire, new Scope()) }
}

it('G07 says that a file was made, also when a folder above the open one cannot be read afterwards [cap:WORK-K1]', async () => {
  const { life, made, broken, library } = shelves()
  const path = library.path.of('a_1')
  life.follow(path.subscribe, () => undefined)
  expect(path.view()).toMatchObject({ state: 'ready', value: [{ id: 'w_1' }, { id: 'f_1' }, { id: 'a_1' }] })
  broken.add('f_1')
  expect(await promised(library.create('document', 'Minutes', undefined))).toBe('a_2')
  expect(made).toEqual(['/v1/create'])
  life.close()
})
