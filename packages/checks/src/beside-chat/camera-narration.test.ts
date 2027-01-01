import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { read, readDeck } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { given, sent } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'
import { moviePoster } from '../decks/try-deck.ts'
const announced = {
  announced: {
    'edit deck addSlide': '2026-12-20',
    'edit deck moveSlides': '2026-12-20',
    'edit deck setMedia': '2026-12-20',
  },
  able: {},
}
it('D11 D12 explicitly authorizes a synthetic camera and microphone, reviews locally and reopens the movie on its slide [cap:SL-45] [cap:SL-43] [cap:CMD-DECK-SET-MEDIA]', async () => {
  const site = await Site.open({ announced })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Synthetic video narration', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const source = await page.evaluateHandle(() => {
      const canvas = document.createElement('canvas')
      canvas.width = 160
      canvas.height = 90
      const paint = canvas.getContext('2d')
      if (!paint) throw new Error('Synthetic video canvas unavailable')
      const tracks: MediaStreamTrack[] = []
      const contexts: AudioContext[] = []
      let attempts = 0,
        draws = 0
      const draw = () => {
        paint.fillStyle = draws++ % 2 === 0 ? '#002a98' : '#903514'
        paint.fillRect(0, 0, canvas.width, canvas.height)
      }
      const create = async (options: MediaStreamConstraints) => {
        attempts++
        if (options.audio !== true || options.video !== true) throw new Error('Expected both synthetic inputs')
        const context = new AudioContext()
        contexts.push(context)
        const oscillator = context.createOscillator(),
          audio = context.createMediaStreamDestination()
        oscillator.connect(audio)
        oscillator.start()
        await context.resume()
        const stream = canvas.captureStream(15)
        for (const t of audio.stream.getAudioTracks()) stream.addTrack(t)
        tracks.push(...stream.getTracks())
        draw()
        return stream
      }
      Object.defineProperty(navigator, 'mediaDevices', { value: { getUserMedia: create } })
      return {
        status: () => {
          draw()
          return [attempts, tracks.filter((t) => t.readyState === 'live').length]
        },
        hasSounded: () => (contexts.at(-1)?.currentTime ?? 0) > 0.9,
        close: async () => {
          for (const t of tracks) t.stop()
          for (const c of contexts) await c.close()
        },
      }
    })
    const state = () => source.evaluate((s) => s.status())
    const revision = async () => (await boss.do('fetch', { id, what: 'outline' }))['revision']
    const before = await revision()
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    const panel = page.getByRole('region', { name: 'Narration', exact: true })
    const camera = panel.getByRole('checkbox', { name: 'Include camera for this recording', exact: true })
    const mic = panel.getByRole('checkbox', { name: 'Allow microphone for this recording', exact: true })
    const button = (name: string) => panel.getByRole('button', { name, exact: true })
    expect(await camera.count()).toBe(1)
    await camera.check()
    expect(await button('Start recording').isDisabled()).toBe(true)
    expect(await state()).toEqual([0, 0])
    await mic.check()
    await button('Start recording').click()
    await until(state, [1, 2], 5)
    await button('Discard recording').click()
    await until(state, [1, 0], 5)
    expect(await camera.isChecked()).toBe(false)
    expect(await mic.isChecked()).toBe(false)
    await mic.check()
    await camera.check()
    await button('Start recording').click()
    await until(state, [2, 2], 5)
    await until(
      async () => {
        await state()
        return panel.getByText('Recording 0:01', { exact: true }).count()
      },
      1,
      5,
    )
    await until(
      async () => {
        await state()
        return source.evaluate((s) => s.hasSounded())
      },
      true,
      10,
    )
    await button('Stop recording').click()
    await until(state, [2, 0], 5)
    const video = panel.locator('video')
    await video.waitFor({ timeout: 8000 })
    await until(
      () => video.evaluate((e) => e instanceof HTMLVideoElement && e.readyState >= 2 && e.videoWidth === 160),
      true,
      5,
    )
    expect(await revision()).toBe(before)
    await button('Attach narration').click()
    const first = 'Slide 1/Narration 1'
    await until(
      async () => JSON.stringify(await boss.read(id, { place: first })),
      expect.stringContaining('video/mp4'),
      15,
    )
    await boss.edit(id, [{ edit: 'moveSlides', slides: ['Slide 1'], where: 'end' }])
    const returned = await given(boss, id)
    const deck = readDeck(returned).deck
    const place = 'Slide 2/Narration 1'
    const result = read(deck, { place, what: 'content', role: 'editor', after: undefined, limit: 100 })
    if (isRefusal(result)) throw new Error('Missing attached camera recording')
    const media = result.text?.[0]?.media
    expect(media).toMatchObject({
      kind: 'video',
      width: 160,
      height: 90,
      format: 'video/mp4',
      poster: 'image/png',
      playback: 'automatic',
      startMs: 0,
    })
    expect(media?.durationMs).toBeGreaterThan(500)
    expect(media?.durationMs).toBe(media?.endMs)
    expect(await boss.read(id, { place })).toMatchObject({ text: [{ media }] })
    const file = OfficePackage.open(returned)
    const path = file.paths.find((p) => p.endsWith('.mp4'))
    const bytes = Buffer.from(file.bytes(path ?? '') ?? [])
    const run = bytes.indexOf('trun'),
      header = bytes.indexOf('tfhd')
    expect(run).toBeGreaterThan(0)
    expect(header).toBeGreaterThan(0)
    const poster = await sent(boss, 'Cover.png', moviePoster)
    const attached = await revision()
    for (const position of [run + 12, header + 8]) {
      const bad = Buffer.from(bytes)
      bad.writeUInt32BE(0x7fffffff, position)
      const upload = await sent(boss, 'Incomplete.mp4', bad)
      expect(await boss.tryEdit(id, [{ edit: 'setMedia', at: 'Slide 2', upload, poster }])).toHaveProperty(
        'refused',
        'invalid',
      )
    }
    expect(await revision()).toEqual(attached)
    await source.evaluate((s) => s.close())
    await source.dispose()
  } finally {
    await site.close()
  }
}, 90000)
