import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { read, readDeck } from '@office/deck'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'
const announced = {
  announced: {
    'edit deck addSlide': '2026-12-20',
    'edit deck moveSlides': '2026-12-20',
    'edit deck setMedia': '2026-12-20',
  },
  able: {},
}
async function prepared(site: Site) {
  const { boss, shared } = await site.found()
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Synthetic narration', in: shared }))
  await boss.edit(id, [
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
  ])
  const { page } = await site.as(boss, '/files/' + id)
  const source = await page.evaluateHandle(() => {
    let attempts = 0
    let mode: 'accept' | 'deny' | 'pending' = 'accept'
    let resume: (() => void) | undefined
    const tracks: MediaStreamTrack[] = []
    const contexts: AudioContext[] = []
    const steps: string[] = []
    const recorders: MediaRecorder[] = []
    const { start } = MediaRecorder.prototype
    MediaRecorder.prototype.start = function (this: MediaRecorder, slice?: number) {
      recorders.push(this)
      steps.push('start')
      this.addEventListener('dataavailable', ({ data }) => steps.push(`data ${data.size}`))
      this.addEventListener('stop', () => steps.push('stop'))
      this.addEventListener('error', () => steps.push('error'))
      start.call(this, slice)
    }
    const { decodeAudioData } = OfflineAudioContext.prototype
    OfflineAudioContext.prototype.decodeAudioData = function (this: OfflineAudioContext, bytes: ArrayBuffer) {
      steps.push(`decode ${bytes.byteLength}`)
      const sound = decodeAudioData.call(this, bytes)
      sound.then(
        ({ length }) => steps.push(`decoded ${length}`),
        (error: unknown) => steps.push(`not decoded: ${String(error)}`),
      )
      return sound
    }
    const create = async (options: MediaStreamConstraints) => {
      attempts++
      if (options.audio !== true || options.video !== false)
        throw new Error('Only a synthetic microphone was requested')
      if (mode === 'deny') throw new DOMException('Denied by test', 'NotAllowedError')
      const context = new AudioContext()
      contexts.push(context)
      const signal = context.createOscillator()
      const stream = context.createMediaStreamDestination()
      signal.connect(stream)
      signal.start()
      tracks.push(...stream.stream.getTracks())
      await context.resume()
      while (context.currentTime === 0) await new Promise((go) => setTimeout(go, 10))
      if (mode === 'pending')
        await new Promise<void>((done) => {
          resume = done
        })
      return stream.stream
    }
    Object.defineProperty(navigator, 'mediaDevices', { value: { getUserMedia: create } })
    return {
      state: () => ({ attempts, active: tracks.filter((t) => t.readyState === 'live').length }),
      steps: () => ({
        steps,
        recorders: recorders.map(({ state }) => state),
        sounds: contexts.map(({ state }) => state),
        page: document.visibilityState,
      }),
      set: (which: typeof mode) => {
        mode = which
      },
      grant: () => {
        resume?.()
      },
      close: async () => {
        for (const t of tracks) t.stop()
        for (const c of contexts) await c.close()
      },
    }
  })
  const status = () => source.evaluate((s) => s.state())
  const close = async () => {
    await source.evaluate((s) => s.close())
    await source.dispose()
  }
  const panel = page.getByRole('region', { name: 'Narration', exact: true })
  const heard = async () => {
    await panel
      .locator('audio')
      .waitFor({ timeout: 8000 })
      .catch(async (error: unknown) => {
        const [shows, known] = await Promise.all([panel.innerText(), source.evaluate((s) => s.steps())])
        throw new Error(`No audio came. The window shows "${shows}". ${JSON.stringify(known)}`, { cause: error })
      })
  }
  const revision = async () => (await boss.do('fetch', { id, what: 'outline' }))['revision']
  await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
  const consent = panel.getByRole('checkbox', { name: 'Allow microphone for this recording', exact: true })
  const button = (name: string) => panel.getByRole('button', { name, exact: true })
  const start = button('Start recording')
  const begin = async () => {
    await consent.check()
    await start.click()
  }
  return { id, boss, page, status, close, source, revision, heard, panel, consent, button, start, begin }
}
it('D11 D12 asks for consent, stops a synthetic microphone, and keeps the narration with its reordered slide [cap:SL-45] [cap:SL-42] [cap:CMD-DECK-SET-MEDIA]', async () => {
  const site = await Site.open({ announced })
  try {
    const { panel, status, close, start, begin, button, boss, id, revision, heard } = await prepared(site)
    expect(await panel.count()).toBe(1)
    const before = await revision()
    expect(await start.isDisabled()).toBe(true)
    expect(await status()).toEqual({ attempts: 0, active: 0 })
    await begin()
    await until(status, { attempts: 1, active: 1 }, 5)
    await panel.getByText('Recording 0:01', { exact: true }).waitFor({ timeout: 5000 })
    await button('Stop recording').click()
    await until(status, { attempts: 1, active: 0 }, 5)
    await heard()
    expect(await revision()).toEqual(before)
    await button('Attach narration').click()
    const saved = async () => boss.read(id, { place: 'Slide 1/Narration 1' })
    await until(async () => JSON.stringify(await saved()), expect.stringContaining('audio/wav'), 12)
    const content = await saved()
    expect(content).toMatchObject({ text: [{ media: { kind: 'audio', playback: 'automatic', startMs: 0 } }] })
    await boss.edit(id, [{ edit: 'moveSlides', slides: ['Slide 1'], where: 'end' }])
    const moved = await boss.read(id, { place: 'Slide 2/Narration 1' })
    const deck = readDeck(await given(boss, id)).deck
    const result = read(deck, {
      place: 'Slide 2/Narration 1',
      what: 'content',
      role: 'editor',
      limit: 100,
      after: undefined,
    })
    if (isRefusal(result)) throw new Error('Narration lost after reorder')
    const media = result.text?.[0]?.media
    expect(media?.durationMs).toBeGreaterThan(500)
    expect(media?.durationMs).toBe(media?.endMs)
    expect(moved).toMatchObject({ text: [{ media }] })
    expect(content).toMatchObject({ text: [{ media }] })
    await close()
  } finally {
    await site.close()
  }
}, 90000)
it('D11 D12 requires fresh consent after denial, cancels a microphone and releases a late grant after leaving the slide [cap:SL-45]', async () => {
  const site = await Site.open({ announced })
  try {
    const { panel, status, close, begin, start, source, button, page, revision, consent } = await prepared(site)
    expect(await panel.count()).toBe(1)
    const before = await revision()
    await source.evaluate((s) => s.set('deny'))
    await begin()
    await until(status, { attempts: 1, active: 0 }, 5)
    await panel
      .getByText('Recording unavailable. Check device access and try again.', { exact: true })
      .waitFor({ timeout: 5000 })
    expect(await consent.isChecked()).toBe(false)
    expect(await start.isDisabled()).toBe(true)
    await source.evaluate((s) => s.set('accept'))
    await begin()
    await until(status, { attempts: 2, active: 1 }, 5)
    await button('Discard recording').click()
    await until(status, { attempts: 2, active: 0 }, 5)
    expect(await consent.isChecked()).toBe(false)
    await begin()
    await until(status, { attempts: 3, active: 1 }, 5)
    await page.getByRole('option', { name: /^Slide 2/ }).click()
    await until(status, { attempts: 3, active: 0 }, 5)
    await source.evaluate((s) => s.set('pending'))
    await begin()
    await until(status, { attempts: 4, active: 1 }, 5)
    await page.getByRole('option', { name: /^Slide 1/ }).click()
    await source.evaluate((s) => s.grant())
    await until(status, { attempts: 4, active: 0 }, 5)
    expect(await consent.isChecked()).toBe(false)
    expect(await revision()).toEqual(before)
    await close()
  } finally {
    await site.close()
  }
}, 90000)
