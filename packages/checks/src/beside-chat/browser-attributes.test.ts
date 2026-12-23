import { expect, it } from 'vitest'
import { Site } from './site.ts'

const picture =
  'src="data:image/svg+xml,%3Csvg xmlns=%22http://www.w3.org/2000/svg%22 width=%228%22 height=%224%22/%3E"'
const cases = [
  { plain: '<div>a</div>', set: '<div hidden>a</div>', changes: 'display' },
  { plain: '<div>a</div>', set: '<div draggable="true">a</div>', changes: '-webkit-user-drag' },
  { plain: `<img ${picture}>`, set: `<img draggable="false" ${picture}>`, changes: '-webkit-user-drag' },
  { plain: '<div>a</div>', set: '<div contenteditable="true">a</div>', changes: 'line-break' },
  { plain: '<div>a</div>', set: '<div contenteditable="plaintext-only">a</div>', changes: 'line-break' },
  { plain: '<textarea>a</textarea>', set: '<textarea wrap="off">a</textarea>', changes: 'text-wrap-mode' },
  { plain: `<img ${picture}>`, set: `<img width="80" ${picture}>`, changes: 'width' },
  { plain: `<img ${picture}>`, set: `<img height="40" ${picture}>`, changes: 'height' },
  { plain: '<video></video>', set: '<video width="80"></video>', changes: 'width' },
  { plain: '<iframe></iframe>', set: '<iframe height="40"></iframe>', changes: 'height' },
  { plain: '<canvas></canvas>', set: '<canvas width="80"></canvas>', changes: 'width' },
  { plain: '<div>a</div>', set: '<div dir="rtl">a</div>', changes: 'direction' },
  { plain: '<div>a</div>', set: '<div popover>a</div>', changes: 'display' },
  { plain: '<dialog>a</dialog>', set: '<dialog open>a</dialog>', changes: 'display' },
  { plain: '<details>a</details>', set: '<details open>a</details>', changes: 'height' },
  { plain: '<input>', set: '<input size="5">', changes: 'width' },
  { plain: '<textarea></textarea>', set: '<textarea rows="9"></textarea>', changes: 'height' },
  { plain: '<select></select>', set: '<select size="3"></select>', changes: 'height' },
]

it('U10 lets the attributes of the browser work inside our panels, as our own look resets every element [cap:WORK-K2]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const { page, problems } = await site.as(boss, '/folders/' + shared, { width: 1440, height: 900 })
    await page.locator('.ao-files').waitFor()
    const lost = await page.evaluate((all) => {
      const room = document.createElement('div')
      room.style.width = '600px'
      document.querySelector('.ao')?.append(room)
      const shows = (html: string, name: string) => {
        room.innerHTML = html
        const [first] = room.children
        return first === undefined ? undefined : getComputedStyle(first).getPropertyValue(name)
      }
      const without = all.filter(({ plain, set, changes }) => shows(plain, changes) === shows(set, changes))
      room.remove()
      return without.map(({ set }) => set.slice(0, 40))
    }, cases)
    expect(lost).toEqual([])
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
