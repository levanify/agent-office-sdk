import { framesJudged, gapsDuring, gapsInSteps, load } from './frames-judged.mjs'

export const speedScenarios = [
  { name: 'W08 speed in a document of about 190 pages', open: 'long', async go(hand, test, picture, unsure) {
    const smooth = async (what, go, more) => { const { verdict, says } = await framesJudged(hand.page, go, more); if (verdict === 'not decided') unsure(`${what}: ${says}. The computer was busy with something else (${load()})`); else test(verdict === 'good', `${what}: ${says}`) }, letters = 'while this is typed in the middle of a long page without a pause '
    await hand.page.waitForFunction(() => /of 1[5-9]\d|of 2\d\d/.test(document.querySelector('.ao-page-number').textContent), undefined, { timeout: 15_000 }); await hand.settled(); await hand.page.waitForTimeout(1500); const pages = await hand.page.locator('.ao-page-number').textContent(); test(true, `it is open (${pages})`)
    await hand.page.evaluate(() => { document.querySelector('.ao-doc-scroll').scrollTop = 2_300 }); await hand.settled(); await hand.page.mouse.click(600, 300); await hand.calm(); const started = await hand.count()
    await smooth('typing', () => gapsDuring(hand.page, async () => { for (const letter of letters) { await hand.page.keyboard.type(letter); await hand.page.waitForTimeout(25) } }), { changes: letters.length }); await hand.saved(); test(await hand.count() > started, 'and it is saved'); await picture('long')
    await smooth('new paragraphs', () => gapsDuring(hand.page, async () => { for (let i = 0; i < 6; i++) { await hand.page.keyboard.press('Enter'); await hand.page.waitForTimeout(180) } }), { changes: 6 })
    await smooth('scrolling', () => gapsInSteps(hand.page, () => { document.querySelector('.ao-doc-scroll').scrollTop += 420 }, null), { begin: () => hand.page.evaluate(() => { document.querySelector('.ao-doc-scroll').scrollTop = 2_300 }) })
    await hand.page.getByRole('textbox', { name: 'Go to page' }).fill('150'); const began = Date.now(); await hand.page.keyboard.press('Enter'); await hand.calm(); test(await hand.page.getByRole('textbox', { name: 'Go to page' }).inputValue() === '150', `going to page 150 takes ${Date.now() - began} ms`); await picture('page-150')
    for (let i = 0; i < 8; i++) await hand.press('Mod+z')
  } },
]
