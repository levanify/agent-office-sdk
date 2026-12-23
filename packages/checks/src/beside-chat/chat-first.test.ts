import { expect, it } from 'vitest'
import { builtPage } from './built-pages.ts'
import { Site } from './site.ts'

const chatPage = await builtPage('chat')

it('U08 retries a failed initial sign-in before connecting the chat workspace [cap:CHAT-EDIT]', async () => {
  const site = await Site.open()
  try {
    await site.found()
    const address = await site.chat(chatPage, undefined, () => Promise.reject(Error('Unrequested inference')))
    const { page } = await site.window()
    const paths: string[] = []
    page.on('request', (r) => {
      const path = new URL(r.url()).pathname
      if (path === '/v1/me' || path === '/office-token') paths.push(path)
    })
    await page.route('**/office-token', (r) => r.fulfill({ status: 503, body: 'Temporary interruption' }), { times: 1 })
    const first = page.waitForResponse((r) => new URL(r.url()).pathname === '/office-token')
    await page.goto(address)
    expect((await first).status()).toBe(503)
    expect(paths).toEqual(['/office-token'])
    await page.getByRole('button', { name: 'Try again', exact: true }).click({ timeout: 5000 })
    await page.getByRole('searchbox', { name: 'Search everything' }).first().waitFor({ timeout: 10000 })
    expect(paths).toEqual(['/office-token', '/office-token', '/v1/me'])
  } finally {
    await site.close()
  }
}, 90000)
