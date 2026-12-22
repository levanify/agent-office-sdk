import { expect, it } from 'vitest'
import { syntheticWave } from '../decks/try-deck.ts'
import { Site } from './site.ts'
import { idIn } from '../server/test-office.ts'
it('D11 P08 opens local slide audio while keeping the existing restrictions for every other resource [cap:SL-42] [cap:SL-44]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Offline clip', in: shared }))
    const { page, problems } = await site.as(boss, '/files/' + id)
    const policy = (await page.request.get(site.address + '/files/' + id)).headers()['content-security-policy'] ?? ''
    const rules = policy.split('; ').sort()
    expect(rules.filter((r) => !r.startsWith('media-src '))).toEqual(
      [
        "default-src 'self'",
        "script-src 'self' 'wasm-unsafe-eval'",
        "style-src 'self' 'unsafe-inline'",
        "img-src 'self' data: blob:",
        "font-src 'self' data: blob:",
        "connect-src 'self'",
        "worker-src 'self' blob:",
        'frame-src blob:',
        "object-src 'none'",
        "base-uri 'none'",
        "form-action 'self'",
        "frame-ancestors 'self'",
      ].sort(),
    )
    const local = await page.evaluateHandle((samples) => {
      const audio = document.createElement('audio')
      audio.preload = 'metadata'
      audio.src = URL.createObjectURL(new Blob([new Uint8Array(samples)], { type: 'audio/wav' }))
      return audio
    }, Array.from(syntheticWave()))
    try {
      await page.waitForFunction((audio) => audio.error !== null || audio.readyState >= 1, local, { timeout: 6000 })
      const state = await local.evaluate((audio) => audio.error?.message ?? audio.duration)
      expect({ state, blocked: problems.some((p) => p.includes('media-src')) }).toEqual({ state: 2, blocked: false })
    } finally {
      await local.evaluate((audio) => {
        const url = audio.src
        audio.removeAttribute('src')
        audio.load()
        URL.revokeObjectURL(url)
      })
      await local.dispose()
    }
    expect(rules.filter((r) => r.startsWith('media-src '))).toEqual(['media-src blob:'])
  } finally {
    await site.close()
  }
}, 90000)
