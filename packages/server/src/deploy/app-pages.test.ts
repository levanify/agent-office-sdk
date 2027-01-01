import { httpApp, route, webHandler } from '@agent-kit/product/effect'
import { Effect } from 'effect'
import { describe, expect, it } from 'vitest'
import { nothingHere } from '../http/route.ts'
import { fontPages } from './app-pages.ts'

async function statusOf(path: string): Promise<number> {
  const app = httpApp({
      routes: fontPages(new URL('../../../draw/fonts/', import.meta.url)).map(({ method, path, answer }) =>
        route(method, path, (one) => Effect.orDie(answer(one))),
      ),
      missing: () => Effect.sync(nothingHere),
    }),
    ask = Effect.runSync(webHandler(app))
  return (await ask(new Request(`http://localhost${path}`))).status
}

describe('the folder of the fonts', () => {
  it('V11 gives a font, also when its name is written with codes [cap:WORK-H4]', async () => {
    expect(await statusOf('/fonts/Carlito-Regular.ttf')).toBe(200)
    expect(await statusOf('/fonts/Carlito%2DRegular.ttf')).toBe(200)
  })
  it.each([
    '../package.json',
    '%2e%2e/package.json',
    '..%2fpackage.json',
    '%2e%2e%2fpackage.json',
    '..%5cpackage.json',
    '%2fetc%2fpasswd',
    '/etc/passwd',
    './Carlito-Regular.ttf%00',
    '%zz',
    '',
  ])('V11 gives nothing outside of it for %s [cap:WORK-H4]', async (path) => {
    expect(await statusOf(`/fonts/${path}`)).toBe(404)
  })
})
