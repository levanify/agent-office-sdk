import { readFile } from 'node:fs/promises'
import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { moviePoster, syntheticWave } from '../decks/try-deck.ts'
import { sent } from '../server/changed-in-office.ts'
import { idIn, joins, type Caller } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const announced = {
  announced: {
    'edit deck addSlide': '2026-12-20',
    'edit deck addShape': '2026-12-20',
    'edit deck setBuilds': '2026-12-20',
    'edit deck setMedia': '2026-12-20',
    'edit deck setSlide': '2026-12-20',
  },
  able: {},
}
const position = { x: 0, y: 0, width: 960, height: 540 }
const fill = (slide: number, name: string, colour: string, place = position) => ({
  edit: 'addShape',
  slide: `Slide ${slide}`,
  kind: 'rect',
  name,
  position: place,
  look: { fill: colour, line: 'none' },
})
async function shortShow(boss: Caller, folder: string, sound: boolean) {
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Launch', in: folder }))
  for (let i = 0; i < 2; i++) await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  await boss.edit(id, [
    fill(1, 'Red', '#D01010'),
    fill(2, 'Blue', '#1010D0'),
    fill(2, 'Green', '#10B010', { x: 0, y: 0, width: 480, height: 540 }),
    { edit: 'setSlide', slide: 'Slide 1', advanceMs: 1000 },
    { edit: 'setSlide', slide: 'Slide 2', advanceMs: 2000, transition: 'fade', transitionSpeed: 'fast' },
    {
      edit: 'setBuilds',
      slide: 'Slide 2',
      builds: [{ at: 'Slide 2/Green', phase: 'exit', durationMs: 400, delayMs: 1000 }],
    },
  ])
  if (sound) {
    const upload = await sent(boss, 'voice.wav', syntheticWave())
    await boss.edit(id, [
      { edit: 'setMedia', at: 'Slide 2', upload, name: 'Voice', playback: 'automatic', endMs: 1500 },
    ])
  }
  return id
}
async function movieFrom(page: Page): Promise<Buffer> {
  const save = page.getByRole('button', { name: 'Save as a movie', exact: true })
  const [download] = await Promise.all([
    page.waitForEvent('download', { timeout: 60000 }),
    save.click({ timeout: 8000 }),
  ])
  expect(download.suggestedFilename()).toBe('Launch.mp4')
  return readFile(await download.path())
}
const frameCounts = (file: Buffer) => {
  const found: number[] = []
  for (let at = file.indexOf('stsz'); at >= 0; at = file.indexOf('stsz', at + 4)) found.push(file.readUInt32BE(at + 12))
  return found
}
async function inspected(page: Page, movie: Buffer, times: readonly number[], sound: boolean) {
  const video = await page.evaluateHandle((base64) => {
    const film = document.createElement('video')
    film.muted = true
    film.src = URL.createObjectURL(
      new Blob([Uint8Array.from(atob(base64), (c) => c.charCodeAt(0))], { type: 'video/mp4' }),
    )
    return film
  }, movie.toString('base64'))
  const still = () => page.waitForFunction((film) => film.readyState >= 2 && !film.seeking, video, { timeout: 15000 })
  await still()
  const seen: (readonly string[])[] = []
  for (const time of times) {
    await video.evaluate((film, at) => {
      film.currentTime = at
    }, time)
    await still()
    seen.push(
      await video.evaluate((film) => {
        const canvas = document.createElement('canvas')
        canvas.width = film.videoWidth
        canvas.height = film.videoHeight
        const context = canvas.getContext('2d', { willReadFrequently: true })
        if (context === null) throw new Error('No canvas')
        context.drawImage(film, 0, 0)
        return [0.25, 0.75].map((x) => {
          const [r = 0, g = 0, b = 0] = context.getImageData(canvas.width * x, canvas.height / 2, 1, 1).data
          if (r > 150 && g < 80 && b < 80) return 'red'
          if (g > 120 && r < 80 && b < 80) return 'green'
          if (b > 150 && r < 80 && g < 80) return 'blue'
          return `${r} ${g} ${b}`
        })
      }),
    )
  }
  const { size, duration } = await video.evaluate((film) => ({
    size: [film.videoWidth, film.videoHeight],
    duration: film.duration,
  }))
  const loud = sound
    ? await page.evaluate(async (base64) => {
        const bytes = Uint8Array.from(atob(base64), (c) => c.charCodeAt(0))
        const heard = await new OfflineAudioContext(1, 1, 48000).decodeAudioData(bytes.buffer)
        return Array.from(heard.getChannelData(0)).flatMap((v, i) => (Math.abs(v) > 0.012 ? [i / 48000] : []))
      }, movie.toString('base64'))
    : []
  return { size, duration, seen, first: loud[0], last: loud.at(-1) }
}
function expectSoundAt(first: number | undefined, last: number | undefined): void {
  const late = [(first ?? 0) - 1, (last ?? 0) - 2.5].map((seconds) => Math.round(seconds * 1000))
  expect(late.filter((ms) => Math.abs(ms) > 15)).toEqual([])
}
it('D12 U10 writes a timed show as a movie with its exact length, sound at the right moment and the final state of the last slide [cap:SL-65]', async () => {
  const site = await Site.open({ announced })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const id = await shortShow(boss, shared, true)
    const revision = async () => (await boss.do('fetch', { id, what: 'outline' }))['revision']
    const before = await revision()
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    await page.getByRole('combobox', { name: /^Movie speed/ }).selectOption('24')
    const movie = await movieFrom(page)
    expect(frameCounts(movie)[0]).toBe(72)
    expect(movie.includes('mp4a')).toBe(true)
    const { size, duration, seen, first, last } = await inspected(page, movie, [0.5, 0.95, 1.5, 1.9, 2.98], true)
    expect(size).toEqual([1280, 720])
    expect(Math.abs(duration - 3)).toBeLessThan(0.03)
    expect(seen).toEqual([
      ['red', 'red'],
      ['red', 'red'],
      ['green', 'blue'],
      ['green', 'blue'],
      ['blue', 'blue'],
    ])
    expectSoundAt(first, last)
    expect(await revision()).toBe(before)
    const viewer = await joins(site.office, team, 'vera', 'viewer')
    const { page: seenBy } = await site.as(viewer, '/files/' + id)
    await seenBy.getByRole('button', { name: 'Present', exact: true }).waitFor({ timeout: 8000 })
    expect(await seenBy.getByRole('button', { name: 'Save as a movie', exact: true }).count()).toBe(0)
  } finally {
    await site.close()
  }
}, 120000)
it('D11 D12 U10 keeps the picture and the sound of a video on a slide in step in the movie [cap:SL-65]', async () => {
  const site = await Site.open({ announced })
  try {
    const { boss, shared } = await site.found()
    const made = async (id: string) => {
      const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
      await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
      return { page, movie: await movieFrom(page) }
    }
    const { movie: clip } = await made(await shortShow(boss, shared, true)),
      id = idIn(await boss.do('create', { type: 'deck', title: 'Launch', in: shared })),
      upload = await sent(boss, 'clip.mp4', new Uint8Array(clip)),
      poster = await sent(boss, 'poster.png', moviePoster)
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await boss.edit(id, [
      { edit: 'setMedia', at: 'Slide 1', upload, poster, name: 'Clip', playback: 'automatic', position },
      { edit: 'setSlide', slide: 'Slide 1', advanceMs: 3000 },
    ])
    const { page, movie } = await made(id),
      { duration, seen, first, last } = await inspected(page, movie, [0.5, 1.9, 2.9], true)
    expect(Math.abs(duration - 3)).toBeLessThan(0.03)
    expect(seen).toEqual([
      ['red', 'red'],
      ['green', 'blue'],
      ['blue', 'blue'],
    ])
    expectSoundAt(first, last)
  } finally {
    await site.close()
  }
}, 180000)
it('D12 U10 stops a movie on request without a file, refuses one that is too long and writes a silent show without a sound track [cap:SL-65]', async () => {
  const site = await Site.open({ announced })
  try {
    const { boss, shared } = await site.found()
    const id = await shortShow(boss, shared, false)
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    const status = () => page.getByRole('status', { name: 'Movie status', exact: true }).innerText()
    const files: string[] = []
    page.on('download', (download) => files.push(download.suggestedFilename()))
    await boss.edit(id, [{ edit: 'setSlide', slide: 'Slide 1', advanceMs: 600000 }])
    await until(
      async () =>
        (await page.getByRole('region', { name: 'Movie', exact: true }).innerText()).includes('602.0 seconds'),
      true,
      8,
    )
    await page.getByRole('button', { name: 'Save as a movie', exact: true }).click()
    await page.getByRole('progressbar', { name: 'Movie progress', exact: true }).waitFor({ timeout: 8000 })
    await page.getByRole('button', { name: 'Stop the movie', exact: true }).click()
    await until(status, 'Stopped. No movie was saved', 8)
    await boss.edit(id, [{ edit: 'setSlide', slide: 'Slide 1', advanceMs: 1800000 }])
    await until(
      async () =>
        (await page.getByRole('region', { name: 'Movie', exact: true }).innerText()).includes('1802.0 seconds'),
      true,
      8,
    )
    await page.getByRole('button', { name: 'Save as a movie', exact: true }).click()
    await until(status, 'A movie can last 30 minutes. Shorten the slide times or the range', 8)
    expect(files).toEqual([])
    await boss.edit(id, [{ edit: 'setSlide', slide: 'Slide 1', advanceMs: 1000 }])
    await until(
      async () =>
        (await page.getByRole('region', { name: 'Movie', exact: true }).innerText()).includes('2 slides, 3.0 seconds'),
      true,
      8,
    )
    const movie = await movieFrom(page)
    expect(movie.includes('mp4a')).toBe(false)
    const { duration, seen } = await inspected(page, movie, [0.5], false)
    expect(seen).toEqual([['red', 'red']])
    expect(Math.abs(duration - 3)).toBeLessThan(0.03)
  } finally {
    await site.close()
  }
}, 120000)
