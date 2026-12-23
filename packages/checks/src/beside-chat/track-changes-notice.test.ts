import { join } from 'node:path'
import { expect, it } from 'vitest'
import { given, inOffice, sendBack, textsOf } from '../server/changed-in-office.ts'
import { good, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const pictures = process.env['PICTURES']

it('W07 keeps saying that typing is not marked while somebody edits a Word file with Track Changes on [cap:DO-60]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found(),
      made = idIn(await boss.do('create', { type: 'document', title: 'Made', in: shared })),
      bytes = inOffice(await given(boss, made), (text, path) =>
        path === 'word/settings.xml' ? text.replace(/<w:zoom[^>]*>/, '$&<w:trackRevisions/>') : text,
      ),
      id = idIn(good(await sendBack(boss, 'docx', bytes, { in: shared, asNew: true }))),
      { page, problems } = await site.as(boss, `/files/${id}`, { width: 1280, height: 800 }),
      notice = page.getByRole('button', { name: 'Track Changes is on, but typing here is not marked' })
    await notice.waitFor()
    await page.getByRole('textbox', { name: 'Document', exact: true }).focus()
    await page.keyboard.type('Four units sold')
    await until(() => textsOf(boss, id), ['Four units sold'])
    expect(await notice.isVisible()).toBe(true)
    await notice.click()
    await page.getByText('To mark a change for a reviewer, use Suggest a change').waitFor()
    if (pictures !== undefined) await page.screenshot({ path: join(pictures, 'track-changes-notice.png') })
    await page.reload()
    await notice.waitFor()
    for (const width of [768, 390]) {
      await page.setViewportSize({ width, height: 800 })
      await expect.poll(() => page.evaluate(() => document.documentElement.scrollWidth)).toBe(width)
      const [sign, words] = await Promise.all(
        [notice, page.getByRole('button', { name: 'Word count' })].map((one) => one.boundingBox()),
      )
      expect(sign?.width).toBeGreaterThanOrEqual(14)
      expect((sign?.x ?? width) + (sign?.width ?? 0)).toBeLessThanOrEqual(words?.x ?? 0)
      expect(await notice.evaluate((all) => all.scrollWidth <= all.clientWidth)).toBe(true)
      if (pictures !== undefined) await page.screenshot({ path: join(pictures, `track-changes-notice-${width}.png`) })
    }
    const { page: other } = await site.as(boss, `/files/${made}`)
    await other.getByRole('textbox', { name: 'Document', exact: true }).waitFor()
    expect(await other.getByText('Track Changes is on').count()).toBe(0)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
