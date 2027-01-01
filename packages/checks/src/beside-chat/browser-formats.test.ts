import { smallService } from '../server/small-service.ts'
import { chromium } from 'playwright-core'
import { expect, it } from 'vitest'

it('M07 finds AAC sound in Chrome on a Mac and not on Linux, which is why GitHub leaves the movies with sound out [cap:SL-65]', async () => {
  const server = await smallService(
      () => new Response('<!doctype html><title>Formats</title>', { headers: { 'content-type': 'text/html' } }),
    ),
    chrome = await chromium.launch({ channel: 'chrome' })
  try {
    const page = await chrome.newPage()
    await page.goto(`http://localhost:${server.port}/`)
    const writes = await page.evaluate(async () => ({
      pictures: (await VideoEncoder.isConfigSupported({ codec: 'avc1.42E033', width: 1280, height: 720 })).supported,
      sound: (await AudioEncoder.isConfigSupported({ codec: 'mp4a.40.2', sampleRate: 48_000, numberOfChannels: 2 }))
        .supported,
      recording: MediaRecorder.isTypeSupported('video/mp4;codecs=avc1.42001E,mp4a.40.2'),
    }))
    const onAMac = process.platform === 'darwin'
    expect(writes).toEqual({ pictures: true, sound: onAMac, recording: onAMac })
  } finally {
    await chrome.close()
    await server.stop()
  }
})
