import { expect, it } from 'vitest'
import { syntheticWave } from '../decks/try-deck.ts'
import { sent } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const announced = {
  announced: { 'edit deck addSlide': '2026-12-20', 'edit deck setMedia': '2026-12-20' },
  able: {},
}

it('D11 D12 U10 says what this browser cannot do with a movie with sound and with a camera, and what to use instead [cap:SL-65] [cap:SL-45]', async () => {
  const site = await Site.open({ announced })
  try {
    const { boss, shared } = await site.found(),
      id = idIn(await boss.do('create', { type: 'deck', title: 'Launch', in: shared })),
      upload = await sent(boss, 'voice.wav', syntheticWave())
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await boss.edit(id, [{ edit: 'setMedia', at: 'Slide 1', upload, name: 'Voice', playback: 'automatic' }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    await page.evaluate(() => {
      AudioEncoder.isConfigSupported = async (config) => ({ config, supported: false })
      MediaRecorder.isTypeSupported = () => false
    })
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    await page.getByRole('button', { name: 'Save as a movie', exact: true }).click()
    const status = page.getByRole('status', { name: 'Movie status', exact: true })
    await until(
      () => status.innerText(),
      'This browser cannot write sound into a movie. Use Chrome on a Mac or on Windows',
      8,
    )
    const panel = page.getByRole('region', { name: 'Narration', exact: true })
    await panel.getByRole('checkbox', { name: 'Include camera for this recording', exact: true }).check()
    await panel.getByRole('checkbox', { name: 'Allow microphone for this recording', exact: true }).check()
    await panel.getByRole('button', { name: 'Start recording', exact: true }).click()
    const words = 'This browser cannot record a camera. Record only your voice, or use Chrome on a Mac or on Windows.'
    await until(() => panel.getByRole('alert').innerText(), words, 8)
    expect(await panel.getByRole('button', { name: 'Start recording', exact: true }).count()).toBe(1)
  } finally {
    await site.close()
  }
}, 120_000)
