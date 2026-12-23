import { expect, it } from 'vitest'
import { until } from './hands.ts'
import { announced, inspected, movieFrom, shortShow } from './movie-of-a-deck.ts'
import { Site } from './site.ts'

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
