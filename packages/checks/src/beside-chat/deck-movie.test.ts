import { expect, it } from 'vitest'
import { moviePoster } from '../decks/try-deck.ts'
import { sent } from '../server/changed-in-office.ts'
import { idIn, joins } from '../server/test-office.ts'
import { announced, expectSoundAt, frameCounts, inspected, movieFrom, position, shortShow } from './movie-of-a-deck.ts'
import { Site } from './site.ts'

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
