const slowest = async (hand, work) => {
  await hand.page.evaluate(() => { const gaps = [], long = []; let last = performance.now(), on = true; const frame = (now) => { gaps.push(now - last); last = now; if (on) requestAnimationFrame(frame) }; requestAnimationFrame(frame); const watch = new PerformanceObserver((list) => { for (const e of list.getEntries()) long.push(e.duration) }); watch.observe({ type: 'longtask' }); globalThis.measured = () => { on = false; watch.disconnect(); return { gaps: gaps.slice(2), long } } })
  await work()
  const { gaps, long } = await hand.page.evaluate(() => globalThis.measured()), sorted = gaps.toSorted((a, b) => a - b), at = (share) => Math.round(sorted[Math.min(sorted.length - 1, Math.floor(sorted.length * share))] * 10) / 10
  return { frames: gaps.length, half: at(0.5), most: at(0.95), worst: at(1), long: long.length, longest: Math.round(Math.max(0, ...long)) }
}
const said = ({ frames, half, most, worst, long, longest }) => `${frames} frames, half within ${half} ms, 95 of 100 within ${most} ms, slowest ${worst} ms, ${long} long tasks up to ${longest} ms`
export const speedScenarios = [
  { name: 'W08 speed in a document of about 190 pages', open: 'long', async go(hand, test, picture) {
    await hand.page.waitForFunction(() => /of 1[5-9]\d|of 2\d\d/.test(document.querySelector('.ao-page-number').textContent), undefined, { timeout: 15_000 }); await hand.settled(); await hand.page.waitForTimeout(1500); const pages = await hand.page.locator('.ao-page-number').textContent(); test(true, `it is open (${pages})`)
    await hand.page.evaluate(() => { document.querySelector('.ao-doc-scroll').scrollTop = 2_300 }); await hand.settled(); await hand.page.mouse.click(600, 300); await hand.calm(); const started = await hand.count()
    const typed = await slowest(hand, async () => { for (const letter of 'while this is typed in the middle of a long page without a pause ') { await hand.page.keyboard.type(letter); await hand.page.waitForTimeout(25) } }); test(typed.most <= 34, `typing: ${said(typed)}`); await hand.saved(); test(await hand.count() > started, 'and it is saved'); await picture('long')
    const entered = await slowest(hand, async () => { for (let i = 0; i < 6; i++) { await hand.page.keyboard.press('Enter'); await hand.page.waitForTimeout(180) } }); test(entered.most <= 50, `new paragraphs: ${said(entered)}`)
    const scrolled = await slowest(hand, async () => { await hand.page.mouse.move(600, 400); for (let i = 0; i < 60; i++) { await hand.page.mouse.wheel(0, 420); await hand.page.waitForTimeout(16) } }); test(scrolled.most <= 34, `scrolling: ${said(scrolled)}`)
    await hand.page.getByRole('textbox', { name: 'Go to page' }).fill('150'); const began = Date.now(); await hand.page.keyboard.press('Enter'); await hand.calm(); test(await hand.page.getByRole('textbox', { name: 'Go to page' }).inputValue() === '150', `going to page 150 takes ${Date.now() - began} ms`); await picture('page-150')
    for (let i = 0; i < 8; i++) await hand.press('Mod+z')
  } },
]
