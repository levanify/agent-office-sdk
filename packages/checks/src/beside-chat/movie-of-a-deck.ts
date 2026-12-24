import { readFile } from 'node:fs/promises'
import type { Page } from 'playwright-core'
import { expect } from 'vitest'
import { syntheticWave } from '../decks/try-deck.ts'
import { sent } from '../server/changed-in-office.ts'
import { idIn, type Caller } from '../server/test-office.ts'

export const announced = {
  announced: {
    'edit deck addSlide': '2026-12-20',
    'edit deck addShape': '2026-12-20',
    'edit deck setBuilds': '2026-12-20',
    'edit deck setMedia': '2026-12-20',
    'edit deck setSlide': '2026-12-20',
  },
  able: {},
}
export const position = { x: 0, y: 0, width: 960, height: 540 }
const fill = (slide: number, name: string, colour: string, place = position) => ({
  edit: 'addShape',
  slide: `Slide ${slide}`,
  kind: 'rect',
  name,
  position: place,
  look: { fill: colour, line: 'none' },
})
export async function shortShow(boss: Caller, folder: string, sound: boolean) {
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
export async function movieFrom(page: Page): Promise<Buffer> {
  const save = page.getByRole('button', { name: 'Save as a movie', exact: true })
  const [download] = await Promise.all([
    page.waitForEvent('download', { timeout: 60000 }),
    save.click({ timeout: 8000 }),
  ])
  expect(download.suggestedFilename()).toBe('Launch.mp4')
  return readFile(await download.path())
}
export const frameCounts = (file: Buffer) => {
  const found: number[] = []
  for (let at = file.indexOf('stsz'); at >= 0; at = file.indexOf('stsz', at + 4)) found.push(file.readUInt32BE(at + 12))
  return found
}
export async function inspected(page: Page, movie: Buffer, times: readonly number[], sound: boolean) {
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
  const drawn = () =>
    page.waitForFunction(
      (film) => {
        const context = new OffscreenCanvas(1, 1).getContext('2d')
        context?.drawImage(film, 0, 0, 1, 1)
        return context?.getImageData(0, 0, 1, 1).data[3] === 255
      },
      video,
      { timeout: 15000 },
    )
  const seen: (readonly string[])[] = []
  for (const time of times) {
    await video.evaluate((film, at) => {
      film.currentTime = at
    }, time)
    await still()
    await drawn()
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
export function expectSoundAt(first: number | undefined, last: number | undefined): void {
  const late = [(first ?? 0) - 1, (last ?? 0) - 2.5].map((seconds) => Math.round(seconds * 1000))
  expect(late.filter((ms) => Math.abs(ms) > 15)).toEqual([])
}
