import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { boards, interact, scene, viewport, vector, type PixelPoint } from '@office/board'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { chromium, type Page } from 'playwright-core'
import { z } from 'zod'
import { expect, it } from 'vitest'

const far = 1_000_000_000_000
const east = {
  id: 'b_1',
  parent: null,
  x: far,
  y: -far,
  width: 200,
  height: 100,
  label: 'East',
  clip: true,
  locked: false,
}
const detail = { ...east, id: 'b_2', parent: east.id, x: 160, y: 20, width: 80, height: 30, label: 'Detail' }
const west = { ...east, id: 'b_3', x: -far, y: far, label: 'West' }
const snapshot = { version: 1, title: 'Plan', frames: [east, detail, west] }
const encode = (data: unknown) => new TextEncoder().encode(JSON.stringify(data))
const pixel = (x: number, y: number): PixelPoint => ({ space: 'pixel', x, y })
function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }

it('A01 pans, zooms and edits a portable Board without serializing either private camera [cap:BO-01]', () => {
  const file = value(boards.open(encode(snapshot), host))
  const before = value(file.save())
  const start = value(viewport({ center: { x: -far, y: far }, width: 800, height: 600, zoom: 2 }))
  const first = interact(file, start, 'one'),
    second = interact(file, start, 'two')
  const eastView = value(first.pan(pixel(-4 * far, 4 * far)))
  expect(eastView.camera.center).toEqual({ x: far, y: -far })
  const anchor = pixel(740, 360),
    target = value(eastView.unproject(anchor))
  expect(target).toEqual({ space: 'world', x: far + 170, y: -far + 30 })
  expect(value(value(first.zoomAt(anchor, 4)).unproject(anchor))).toEqual(target)
  expect(second.camera.camera).toEqual(start.camera)
  expect(file.revision).toBe(0)
  expect(value(file.save())).toEqual(before)
  expect(first.drag(pixel(900, 360))).toHaveProperty('refused', 'deleted')
  const drag = value(first.drag(anchor))
  value(drag.release(pixel(760, 380)))
  expect(file.revision).toBe(1)
  const bytes = value(file.save())
  const expected = { ...snapshot, frames: [east, { ...detail, x: 165, y: 25 }, west] }
  expect(z.json().parse(JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes)))).toEqual(expected)
  const reopened = value(boards.open(bytes, host))
  expect(scene(reopened.reader).map(({ id, x, y, parent, paint }) => ({ id, x, y, parent, paint }))).toEqual([
    {
      id: east.id,
      parent: null,
      x: far,
      y: -far,
      paint: { left: far, top: -far, right: far + 200, bottom: -far + 100 },
    },
    {
      id: detail.id,
      parent: east.id,
      x: far + 165,
      y: -far + 25,
      paint: { left: far + 165, top: -far + 25, right: far + 200, bottom: -far + 55 },
    },
    {
      id: west.id,
      parent: null,
      x: -far,
      y: far,
      paint: { left: -far, top: far, right: -far + 200, bottom: far + 100 },
    },
  ])
  value(reopened.edit([{ edit: 'moveFrame', id: east.id, x: far + 10, y: -far }]))
  expect(scene(reopened.reader)[1]?.x).toBe(far + 175)
  expect(value(file.save())).toEqual(bytes)
  value(reopened.undo())
  expect(value(reopened.save())).toEqual(bytes)
  for (const bad of [
    { ...snapshot, version: 2 },
    { ...snapshot, frames: [east, east] },
    { ...snapshot, frames: [detail] },
    { ...snapshot, frames: [{ ...west, width: 0 }] },
  ]) {
    expect(boards.open(encode(bad), host)).toHaveProperty('refused', 'invalid')
  }
  expect(value(file.save())).toEqual(bytes)
  reopened.dispose()
  file.dispose()
})

const digest = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')
async function inspect(page: Page, bytes: Uint8Array, scale: number) {
  await page.goto('data:image/svg+xml;base64,' + Buffer.from(bytes).toString('base64'))
  return page.evaluate((factor) => {
    const pictures = Array.from(document.querySelectorAll('svg > g'), (group) => {
      const path = group.querySelector('path')
      if (!path) throw Error('Missing frame')
      const rect = path.getBoundingClientRect()
      return [
        group.querySelector('text')?.textContent,
        ...[rect.x, rect.y, rect.width, rect.height].map((n) => n / factor),
      ]
    })
    const hit = (x: number) =>
      document
        .elementFromPoint(x * factor, 45 * factor)
        ?.closest('g')
        ?.querySelector('text')?.textContent ?? 'empty'
    return { pictures, hits: [hit(205), hit(235)] }
  }, scale)
}

it('F09 reopens opposite Board regions in Chrome and preserves world offsets and clipping after native SVG resize [cap:BO-01]', async () => {
  const file = value(boards.open(encode(snapshot), host))
  const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
  const browser = await chromium.launch({ channel: 'chrome', headless: true })
  try {
    const rows: Readonly<Record<string, unknown>>[] = []
    for (const frame of [east, west]) {
      const view = value(viewport({ center: { x: frame.x + 140, y: frame.y + 80 }, zoom: 1, width: 320, height: 200 }))
      const output = value(
        vector(file.reader, { x: view.region.left, y: view.region.top, width: 320, height: 200 }, fonts),
      )
      expect(output.rasterized).toEqual([])
      expect(output.warnings).toEqual([])
      const initial = await browser.newPage()
      const observed = await inspect(initial, output.bytes, 1)
      const resized = await initial.evaluate(() => {
        const svg = document.documentElement
        svg.setAttribute('width', '640')
        svg.setAttribute('height', '400')
        return new XMLSerializer().serializeToString(svg)
      })
      await initial.close()
      const edited = new TextEncoder().encode(resized)
      const second = await browser.newPage()
      const reopened = await inspect(second, edited, 2)
      await second.close()
      const pictures =
        frame === east
          ? [
              ['East', 20, 20, 200, 100],
              ['Detail', 180, 40, 80, 30],
            ]
          : [['West', 20, 20, 200, 100]]
      const hits = frame === east ? ['Detail', 'empty'] : ['West', 'empty']
      expect(observed).toEqual({ pictures, hits })
      expect(reopened).toEqual({ pictures, hits })
      const input = digest(output.bytes),
        saved = digest(edited)
      expect(saved).not.toBe(input)
      for (const [stage, result] of [
        ['original', observed],
        ['resized', reopened],
      ] as const) {
        const record = (at: string, expected: string | number, actual: unknown) => {
          expect(actual).toBe(expected)
          rows.push({
            fixture: frame.label + ' region',
            input,
            saved,
            at: stage + ' ' + at,
            operation: 'Read native SVG geometry in original viewport units and hit-test clipped paths',
            expected,
            actual,
          })
        }
        for (const [index, entry] of pictures.entries()) {
          for (const [n, expected] of entry.entries())
            record(
              String(index + 1) + ' ' + ['label', 'x', 'y', 'width', 'height'][n],
              expected,
              result.pictures[index]?.[n],
            )
        }
        for (const [n, expected] of hits.entries()) record('hit ' + String(n + 1), expected, result.hits[n])
      }
    }
    process.stdout.write('BO01_SVG ' + JSON.stringify({ chrome: browser.version(), rows }) + '\n')
  } finally {
    await browser.close()
    file.dispose()
  }
}, 120_000)
