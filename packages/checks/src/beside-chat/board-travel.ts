import { ownList } from '@office/server'
import type { Page } from 'playwright-core'
import { z } from 'zod'
import { company, idIn } from '../server/test-office.ts'
import { Site } from './site.ts'

const far = 1_000_000_000_000
const positions = z.object({
  revision: z.int(),
  objects: z.array(
    z.object({
      id: z.string(),
      text: z.string(),
      frame: z.object({ x: z.number(), y: z.number(), width: z.number(), height: z.number() }),
    }),
  ),
})

export async function editedBoard() {
  const current = await ownList()
  const site = await Site.open({
    boardFrames: true,
    announced: {
      ...current,
      announced: { ...current.announced, 'edit board addFrame': '2026-12-21', 'edit board moveFrame': '2026-12-21' },
    },
  })
  try {
    const { boss } = await company(site.office, 'travel')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Regions' }))
    const east = { edit: 'addFrame', label: 'East', x: far, y: -far, width: 200, height: 100, clip: true }
    await boss.edit(id, [
      east,
      { ...east, label: 'West', x: -far, y: far },
      ...Array.from({ length: 30 }, (_, i) => ({ ...east, label: 'Middle ' + String(i + 1), x: i * 1000, y: 0 })),
    ])
    const inspect = async () => positions.parse(await boss.read(id, { what: 'object', limit: 100 }))
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    const choose = page.getByLabel('Choose a frame', { exact: true })
    await choose.selectOption({ label: 'West' })
    const x = page.getByLabel('Frame X', { exact: true })
    await x.fill(String(-far + 40))
    await page.getByRole('button', { name: 'Apply frame', exact: true }).click()
    await page.getByRole('status', { name: 'Everything is saved on the server' }).waitFor()
    const before = await inspect()
    if (before.revision !== 2 || before.objects.length !== 32 || before.objects[1]?.frame.x !== -far + 40)
      throw Error('The west edit was not acknowledged')
    await choose.selectOption({ label: 'East' })
    await page.getByRole('button', { name: 'East', exact: true }).waitFor()
    const verify = async () => {
      const after = await inspect()
      if (problems.some((text) => !text.includes('401')) || JSON.stringify(before) !== JSON.stringify(after))
        throw Error('Travel changed the Board or the editor reported an error')
      return after.revision
    }
    return { page, verify, close: () => site.close() }
  } catch (error) {
    await site.close()
    throw error
  }
}

export function travel(page: Page, cycles: number) {
  return page.evaluate(async (count) => {
    const choose = document.querySelector('select[aria-label="Choose a frame"]')
    const canvas = document.querySelector('.ao-board-canvas')
    if (!(choose instanceof HTMLSelectElement) || !(canvas instanceof HTMLElement))
      throw Error('Missing Board controls')
    const beat = () => new Promise<void>((go) => requestAnimationFrame(() => go()))
    const tools = ['Zoom in', 'Pan left', 'Pan right', 'Zoom out'].map((name) => {
      const button = document.querySelector('button[aria-label="' + name + '"]')
      if (!(button instanceof HTMLButtonElement)) throw Error('Missing ' + name)
      return button
    })
    const states = []
    for (let warmup = 0; warmup < 20; warmup++) await beat()
    const width = canvas.clientWidth,
      height = canvas.clientHeight
    let last = performance.now()
    for (let i = 0; i < 2 + count * 5; i++) {
      const step = i === 0 ? 0 : i === 1 ? 3 : (i - 2) % 5
      if (step === 4) {
        choose.selectedIndex = 1 - choose.selectedIndex
        choose.dispatchEvent(new Event('change', { bubbles: true }))
      } else {
        const button = tools[step]
        if (!button) throw Error('Missing step')
        button.click()
      }
      await beat()
      const frames = canvas.querySelectorAll('.ao-board-frame')
      const frame = frames.item(0)
      if (frames.length !== 1 || frame.getAttribute('aria-pressed') !== 'true')
        throw Error('Lost frame or offscreen frame painted')
      const box = frame.getBoundingClientRect(),
        stage = canvas.getBoundingClientRect()
      const name = frame.getAttribute('aria-label'),
        zoom = step <= 2 ? 1.25 : 1
      const dx = box.x - stage.x + box.width / 2 - width / 2,
        dy = box.y - stage.y + box.height / 2 - height / 2
      if (
        name !== (Math.floor(Math.max(0, i - 1) / 5) % 2 === 0 ? 'East' : 'West') ||
        box.width !== 200 * zoom ||
        box.height !== 100 * zoom ||
        Math.abs(dx - (step === 1 ? width / 3 : 0)) > 0.1 ||
        Math.abs(dy) > 0.1
      )
        throw Error(
          'Unexpected rendered Board geometry at ' +
            i +
            ' ' +
            JSON.stringify({ name, dx, dy, width: box.width, height: box.height }),
        )
      const now = performance.now()
      states.push({ name, width: box.width, height: box.height, dx, dy, interval: now - last })
      last = now
    }
    return { states, width, height }
  }, cycles)
}
