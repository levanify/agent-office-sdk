import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { readDeck } from '@office/deck'
import { faultsOfFile } from '@office/ooxml'
import { expect, it } from 'vitest'
import { oldFile } from '../decks/ppt-file.ts'
import { textsOf } from '../server/changed-in-office.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

const title = (words: string) =>
  ({ kind: 1, place: [288, 173, 5_472, 893], placeholder: 0x0f, text: { type: 6, words } }) as const

it('U01 uploads a PPT file from the Files panel, says what became of it, edits its title and downloads PPTX [cap:SL-55]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const { page, problems } = await site.as(boss, '/files/' + shared, { width: 1440, height: 900 })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const item = (name: string) => page.getByRole('menuitem', { name, exact: true })
    await button('New').first().click()
    const [chooser] = await Promise.all([page.waitForEvent('filechooser'), item('Upload files').click()])
    expect((await chooser.element().getAttribute('accept'))?.split(',')).toContain('.ppt')
    const master = [
      { kind: 1, place: [288, 173, 5_472, 893], placeholder: 0x03, text: { type: 6, words: 'Click to edit' } },
    ] as const
    const slides = [
      {
        boxes: [title('Plan for 2001'), { kind: 3, place: [2_880, 2_304, 3_456, 2_592], looks: [[0x181, 0x000000ff]] }],
      },
      { boxes: [title('Costs')] },
    ] as const
    const buffer = Buffer.from(oldFile({ master, slides }))
    await chooser.setFiles({ name: 'Plan 2001.ppt', mimeType: 'application/vnd.ms-powerpoint', buffer })
    await page.getByText('Plan 2001.ppt: This PowerPoint 97–2003 file was turned into a new deck').first().waitFor()
    await page.getByRole('textbox', { name: 'Slide 1' }).waitFor()
    const id = new URL(page.url()).pathname.replace('/files/', '')
    expect(id).not.toBe(shared)
    expect(await textsOf(boss, id)).toEqual(['Plan for 2001', 'Costs'])
    await page.getByRole('textbox', { name: 'Slide 1' }).focus()
    await page.keyboard.press('Tab')
    await page.keyboard.press('F2')
    await page.keyboard.press('ControlOrMeta+a')
    await page.keyboard.type('Plan for 2027')
    await page.keyboard.press('Escape')
    await saved(page)
    await until(() => textsOf(boss, id), ['Plan for 2027', 'Costs'])
    await page.screenshot({ path: join('.local', 'old-deck-upload.png') })
    await button('Download').click()
    const [download] = await Promise.all([page.waitForEvent('download'), item('PowerPoint file').click()])
    expect(download.suggestedFilename()).toBe('Plan 2001.pptx')
    const bytes = await readFile(await download.path())
    expect(faultsOfFile(bytes)).toEqual([])
    expect(readDeck(bytes, 'Plan 2001').deck.slides).toHaveLength(2)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 240_000)
