import { expect, it } from 'vitest'
import { syntheticMovie } from '../decks/try-deck.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = { announced: { 'edit deck addSlide': '2026-12-20', 'edit deck setMedia': '2026-12-20' }, able: {} }
it('D11 D12 extracts a poster and seeks real offline video frames without changing the deck during playback [cap:SL-43] [cap:SL-44] [cap:CMD-DECK-SET-MEDIA]', async () => {
  const site = await Site.open({ announced })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Offline video', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
    ])
    const { page, context } = await site.as(boss, '/files/' + id)
    const read = () => boss.read(id, { place: 'Slide 1/Movie' })
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    const video = page.getByRole('region', { name: 'Slide video', exact: true })
    expect(await video.count()).toBe(1)
    await page.evaluate(() => {
      const { prototype } = OffscreenCanvasRenderingContext2D,
        drawImage = Reflect.get(prototype, 'drawImage')
      let late = 2
      Reflect.set(prototype, 'drawImage', function (this: unknown, ...given: readonly unknown[]) {
        if (given[0] instanceof HTMLVideoElement && late-- > 0) return
        Reflect.apply(drawImage, this, given)
      })
    })
    await video
      .getByLabel('Add video', { exact: true })
      .setInputFiles({ name: 'Movie.mp4', mimeType: 'video/mp4', buffer: Buffer.from(syntheticMovie()) })
    const entry = (text: string) => page.getByLabel(text, { exact: true })
    await entry('Start in milliseconds').waitFor({ timeout: 10000 })
    await entry('Start in milliseconds').fill('250')
    await entry('End in milliseconds').fill('1750')
    await page.getByRole('button', { name: 'Save video', exact: true }).click()
    await until(async () => JSON.stringify(await read()), expect.stringContaining('"startMs":250'), 12)
    const saved = await read()
    expect(saved).toMatchObject({
      text: [
        {
          media: {
            durationMs: 2000,
            format: 'video/mp4',
            width: 96,
            height: 54,
            startMs: 250,
            endMs: 1750,
            poster: 'image/png',
          },
        },
      ],
    })
    await page.reload()
    await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
    const slide = page.getByRole('document', { name: 'Slide 1', exact: true })
    await slide.waitFor({ timeout: 8000 })
    const player = slide.locator('video')
    expect(await player.count()).toBe(1)
    const handle = await player.elementHandle()
    const frame = () =>
      handle.evaluate((e) => {
        if (!(e instanceof HTMLVideoElement)) throw new Error('Missing video track')
        if (e.readyState < 2 || e.seeking) return 'pending'
        const canvas = document.createElement('canvas')
        canvas.width = 1
        canvas.height = 1
        const paint = canvas.getContext('2d')
        if (!paint) throw new Error('Missing playback canvas')
        paint.drawImage(e, 0, 0, 1, 1)
        const [red = 0, , blue = 0] = paint.getImageData(0, 0, 1, 1).data
        return red > 210 && blue < 30 ? 'red' : red < 30 && blue > 210 ? 'blue' : 'other'
      })
    const state = () =>
      handle.evaluate((e) => {
        if (!(e instanceof HTMLVideoElement)) throw new Error('Missing video')
        return { paused: e.paused, source: e.getAttribute('src'), time: Math.round(e.currentTime * 1000) }
      })
    await until(frame, 'red', 5)
    const poster = () =>
      slide.locator('canvas').evaluate((canvas) => {
        if (!(canvas instanceof HTMLCanvasElement)) throw new Error('Missing slide canvas')
        const [red = 0, , blue = 0] =
          canvas.getContext('2d')?.getImageData(Math.floor(canvas.width / 2), Math.floor(canvas.height / 2), 1, 1)
            .data ?? []
        return red > 210 && blue < 30
      })
    await until(poster, true, 5)
    expect((await state()).source).toMatch(/^blob:/)
    await context.setOffline(true)
    try {
      expect(await page.evaluate(() => navigator.onLine)).toBe(false)
      const seek = slide.getByRole('slider', { name: 'Seek Movie' })
      await seek.fill('1250')
      await until(frame, 'blue', 5)
      expect((await state()).time).toBe(1250)
      await seek.press('Home')
      await until(frame, 'red', 5)
      await slide.getByRole('button', { name: 'Play Movie', exact: true }).click()
      await until(async () => (await state()).paused, false, 4)
      await until(frame, 'blue', 5)
      await until(async () => (await state()).paused, true, 5)
      expect((await state()).time).toBe(1750)
      await page.keyboard.press('ArrowRight')
      await page.getByRole('document', { name: 'Slide 2', exact: true }).waitFor({ timeout: 5000 })
      expect(await state()).toMatchObject({ paused: true, source: null })
    } finally {
      await context.setOffline(false)
    }
    expect((await read())['revision']).toEqual(saved['revision'])
  } finally {
    await site.close()
  }
}, 90000)
