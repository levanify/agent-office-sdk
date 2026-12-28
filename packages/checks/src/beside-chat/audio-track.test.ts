import { expect, it } from 'vitest'
import { syntheticWave } from '../decks/try-deck.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'
const announced = { announced: { 'edit deck addSlide': '2026-12-20', 'edit deck setMedia': '2026-12-20' }, able: {} }
const slide = 'Slide 1',
  place = slide + '/Voice'
async function prepared(site: Site, ready: boolean) {
  const { boss, shared } = await site.found()
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Voice cues', in: shared }))
  await boss.edit(id, [
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
  ])
  if (ready) {
    const bytes = syntheticWave(),
      sent = await boss.do('upload', { name: 'Voice.wav', size: bytes.length })
    const response = await fetch(idIn(sent, 'url'), {
      method: 'PUT',
      body: Buffer.from(bytes),
      headers: { 'content-type': 'application/octet-stream' },
    })
    expect(response.status).toBe(200)
    await boss.edit(id, [
      {
        edit: 'setMedia',
        at: slide,
        name: 'Voice',
        upload: idIn(sent, 'uploadId'),
        startMs: 250,
        endMs: 1750,
        fadeInMs: 1250,
        bookmarks: [{ name: 'Beat', atMs: 500 }],
      },
    ])
  }
  const { page } = await site.as(boss, '/files/' + id)
  return { page, read: () => boss.read(id, { place }) }
}
it('D11 D12 uploads a WAV file and saves trim, fades and a named cue from the format panel [cap:SL-42] [cap:SL-44] [cap:CMD-DECK-SET-MEDIA]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, read } = await prepared(site, false)
    const open = async () => {
      await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
      return page.getByRole('region', { name: 'Slide audio', exact: true })
    }
    const audio = await open()
    expect(await audio.count()).toBe(1)
    await audio
      .getByLabel('Add audio', { exact: true })
      .setInputFiles({ name: 'Voice.wav', mimeType: 'audio/wav', buffer: Buffer.from(syntheticWave()) })
    const field = (name: string) => page.getByLabel(name, { exact: true })
    await field('Start in milliseconds').waitFor({ timeout: 10000 })
    await field('Start in milliseconds').fill('250')
    await field('End in milliseconds').fill('1750')
    await field('Fade in milliseconds').fill('100')
    await field('Fade out milliseconds').fill('200')
    await field('Bookmark name').fill('Beat')
    await field('Bookmark in milliseconds').fill('1750')
    const add = page.getByRole('button', { name: 'Add bookmark', exact: true })
    expect(await add.isDisabled()).toBe(true)
    await field('Bookmark in milliseconds').fill('500')
    await add.click()
    await field('Audio playback').selectOption('automatic')
    await page.getByRole('button', { name: 'Save audio', exact: true }).click()
    await until(async () => JSON.stringify(await read()), expect.stringContaining('"name":"Beat"'), 12)
    expect(await read()).toMatchObject({
      text: [
        {
          media: {
            durationMs: 2000,
            startMs: 250,
            endMs: 1750,
            fadeInMs: 100,
            fadeOutMs: 200,
            playback: 'automatic',
            bookmarks: [{ name: 'Beat', atMs: 500 }],
          },
        },
      ],
    })
    await page.reload()
    const again = await open()
    expect(await again.getByLabel('End in milliseconds', { exact: true }).inputValue()).toBe('1750')
    await again.getByRole('button', { name: 'Remove bookmark Beat' }).click()
    await again.getByRole('button', { name: 'Save audio' }).click()
    await until(async () => JSON.stringify(await read()), expect.stringContaining('"bookmarks":[]'), 12)
  } finally {
    await site.close()
  }
}, 90000)
it('D11 D12 plays only the clip, pauses at a cue, seeks and releases its local source on slide exit [cap:SL-42] [cap:SL-44] [cap:CMD-DECK-SET-MEDIA]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, read } = await prepared(site, true)
    const revision = (await read())['revision']
    await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
    const player = page.getByRole('document', { name: slide, exact: true })
    await player.waitFor({ timeout: 8000 })
    const track = player.locator('audio')
    expect(await track.count()).toBe(1)
    const audio = await track.elementHandle()
    const sample = () =>
      audio.evaluate((e) => {
        if (!(e instanceof HTMLAudioElement)) throw new Error('Not an audio track')
        return {
          time: Math.round(e.currentTime * 1000),
          paused: e.paused,
          volume: e.volume,
          source: e.getAttribute('src'),
        }
      })
    await until(async () => (await sample()).time, 250, 5)
    const initial = await sample()
    expect(initial.paused).toBe(true)
    expect(initial.source).toMatch(/^blob:/)
    const play = player.getByRole('button', { name: 'Play Voice', exact: true })
    await play.click()
    const cue = player.getByRole('status', { name: 'Audio bookmark' })
    await until(() => cue.innerText(), 'Beat', 5)
    await player.getByRole('button', { name: 'Pause Voice', exact: true }).click()
    const paused = await sample()
    expect(paused.paused).toBe(true)
    expect(paused.time).toBeGreaterThanOrEqual(500)
    expect(paused.time).toBeLessThan(1750)
    expect(paused.volume).toBeGreaterThan(0)
    expect(paused.volume).toBeLessThan(1)
    const seek = player.getByRole('slider', { name: 'Seek Voice' })
    await seek.press('Home')
    await until(async () => (await sample()).time, 250, 3)
    expect(await cue.innerText()).toBe('')
    await seek.press('End')
    await until(async () => (await sample()).time, 1750, 3)
    expect(await cue.innerText()).toBe('')
    await play.click()
    await until(async () => (await sample()).paused, false, 3)
    await until(async () => (await sample()).paused, true, 5)
    await until(async () => (await sample()).time, 1750, 3)
    await play.click()
    await until(async () => (await sample()).paused, false, 3)
    await page.keyboard.press('ArrowRight')
    await page.getByRole('document', { name: 'Slide 2', exact: true }).waitFor({ timeout: 5000 })
    expect(await sample()).toMatchObject({ paused: true, source: null })
    expect((await read())['revision']).toEqual(revision)
  } finally {
    await site.close()
  }
}, 90000)
