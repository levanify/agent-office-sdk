const composes = async (hand) => { const line = await hand.page.context().newCDPSession(hand.page); return { shows: async (text) => { await line.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length }); await hand.page.waitForTimeout(40) }, ends: async (text) => { await line.send('Input.insertText', { text }); await hand.type('') } } }
const words = async (hand) => (await hand.one('Words')).text
const begin = async (hand) => { await hand.click(200, 360); await hand.page.waitForTimeout(400); await hand.click(200, 360); await hand.press('Mod+a') }
export const moreScenarios = [
  { name: 'D12 guide lines by mouse', async go(hand, test, picture) {
    const { width } = await hand.page.evaluate(() => globalThis.host.view().reader.size), to = width / 2 - 160
    await hand.drag([160, 240], [160 + to + 3, 420], { hold: true, steps: 12 }); await picture('guides'); await hand.page.mouse.up(); await hand.calm()
    const plum = await hand.one('Plum'); test(Math.abs(plum.x + 60 - width / 2) < 0.02, `three points beside the middle of the slide, it goes to ${plum.x + 60} of ${width}`)
    await hand.press('Mod+z'); await hand.drag([160, 240], [160, 262], { steps: 12 }); const beside = await hand.one('Plum'), pear = await hand.one('Pear'); test(beside.y === pear.y, `its top stands at the top of Pear, ${beside.y}`)
    await hand.press('Mod+z'); const before = await hand.count(); await hand.drag([160, 240], [300, 300], { hold: true }); await hand.page.keyboard.press('Escape'); await hand.page.mouse.up(); await hand.calm(); test(await hand.count() === before && (await hand.one('Plum')).x === 100, 'Escape while dragging changes nothing')
  } },
  { name: 'T06 Japanese, Chinese and dead keys', async go(hand, test, picture) {
    const ime = await composes(hand); await begin(hand)
    const from = await hand.count(); for (const step of ['n', 'に', 'にh', 'にほ', 'にほん']) await ime.shows(step)
    await picture('composing'); test(await hand.count() === from, 'nothing is sent while it is being composed'); await ime.shows('日本'); await ime.ends('日本'); test(await words(hand) === '日本', `then it is there once (${await words(hand)})`)
    await hand.press('End'); for (const step of ['z', 'zh', 'zhong']) await ime.shows(step)
    await ime.ends('中文'); test(await words(hand) === '日本中文', `Chinese after it (${await words(hand)})`)
    await ime.shows('\u00b4'); await ime.ends('\u00e9'); await hand.type('t'); test(await words(hand) === '日本中文ét', `a dead key makes one letter (${await words(hand)})`)
    await hand.press('Backspace Backspace'); await hand.type('👩‍👩‍👧'); await hand.press('Backspace'); await hand.type(''); test(await words(hand) === '日本中文', `one Backspace takes a whole face away (${await words(hand)})`)
    await ime.shows('か'); await ime.shows(''); await hand.type(''); test(await words(hand) === '日本中文', 'a composition that is given up leaves nothing')
  } },
  { name: 'T06 right to left', async go(hand, test, picture) {
    await begin(hand); await hand.type('שלום abc'); await hand.press('Home'); await hand.type('1'); await picture('right-to-left'); test(await words(hand) === '1שלום abc', `the words stand in their order (${JSON.stringify(await words(hand))})`)
    await hand.press('Mod+a'); await hand.type('عربي'); await hand.press('Backspace'); await hand.type(''); test(await words(hand) === 'عرب', `Backspace takes the last letter (${await words(hand)})`)
  } },
  { name: 'D12 the keys after a dialog', async go(hand, test) {
    const { page } = hand, dialog = async () => { await hand.button('Table'); await page.locator('dialog[open]').waitFor() }, holds = () => page.evaluate(() => document.activeElement?.getAttribute('aria-label') ?? '')
    await hand.click(160, 240); await dialog(); await page.getByRole('dialog').getByRole('button', { name: 'Cancel' }).click(); await hand.calm(); await page.waitForTimeout(60); await hand.press('ArrowRight'); test((await hand.one('Plum')).x === 101, 'they go back to the chosen shape')
    await dialog(); await page.evaluate(async () => { [...document.querySelectorAll('dialog[open] button')].find((b) => b.textContent === 'Cancel').click(); for (let i = 0; i < 50 && document.querySelector('dialog[open]') !== null; i++) await Promise.resolve(); document.querySelector('.ao-desk textarea:not(.ao-slide-keys)').focus() })
    const at = await holds(); await page.waitForTimeout(100); test(at !== '' && await holds() === at, `a field that was clicked at once keeps them (${at}, then ${await holds()})`)
  } },
  { name: 'D12 zoom and scroll', async go(hand, test, picture) {
    const { page } = hand, fits = await page.getByRole('button', { name: 'Zoom', exact: true }).innerText()
    await hand.item('Zoom', '200%'); const place = async (x, y) => { const box = await page.locator('.ao-slide-area').boundingBox(), at = await page.locator('.ao-slide-scroll').evaluate((e) => ({ left: e.scrollLeft, top: e.scrollTop })); return [box.x + 28 + x * 8 / 3 - at.left, box.y + 36 + y * 8 / 3 - at.top] }
    await page.mouse.move(700, 300); await page.mouse.wheel(-2000, -60); await page.waitForTimeout(300); await hand.calm(); await page.mouse.click(...await place(160, 240)); await hand.calm(); test(await hand.chosen() === 'Plum', 'a click at 200% after scrolling chooses Plum'); await picture('zoomed')
    const [x, y] = await place(160, 240); await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + 80, y + 200, { steps: 8 }); await page.mouse.up(); await hand.calm(); const plum = await hand.one('Plum'); test(Math.abs(plum.x - 130) < 4 && Math.abs(plum.y - 275) < 6, `a drag at 200% moves it to ${plum.x}, ${plum.y}`)
    await hand.item('Zoom', 'Fit the slide'); test(await page.getByRole('button', { name: 'Zoom', exact: true }).innerText() === fits, `and it fits again at ${fits}`)
  } },
  { name: 'D12 a narrow window', size: { width: 720, height: 560, sharp: 1 }, async go(hand, test, picture) {
    await hand.click(160, 240); await hand.press('Mod+1'); await picture('narrow'); const { page } = hand, box = await page.locator('.ao-slide-area').boundingBox(), panel = await page.getByRole('complementary').first().boundingBox()
    test(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'nothing runs out at the side'); test(box.width >= 200 && panel.x + panel.width <= 721, `the slide has ${Math.round(box.width)} and the panel ends at ${Math.round(panel.x + panel.width)}`)
  } },
  { name: 'D13 finance charts and the grid', async go(hand, test, picture) {
    const { page } = hand, last = async () => (await hand.received()).at(-1), pick = async (name, value) => { await page.getByRole('combobox', { name, exact: true }).first().selectOption(value); await hand.calm() }
    await hand.press('PageDown'); await page.mouse.dblclick(...await hand.at(300, 350)); await hand.calm()
    await hand.button('Move after'); const moved = await last(); test(moved.edit !== undefined, `a series moves (${moved.edit})`)
    await page.getByLabel('Label, row 1', { exact: true }).or(page.locator('.ao-chart-grid tbody input').first()).first().click(); await page.evaluate(async () => { await navigator.clipboard.writeText('North\t5\t6\nSouth\t7\t8\nWest\t9\t10\nEast\t11\t12') }); await hand.press('Mod+v'); await hand.button('Use these numbers')
    const { data } = await last(); test(data?.labels?.join() === 'North,South,West,East' && data.series[1].values.join() === '6,8,10,12', `four rows from the clipboard (${JSON.stringify(data?.labels)})`); await picture('pasted-numbers')
    for (const kind of ['bridge', 'growth_line']) {
      await hand.press('Escape Escape'); await hand.button('Chart'); await page.getByRole('dialog').getByRole('combobox', { name: 'Kind', exact: true }).selectOption(kind); await page.getByRole('dialog').getByRole('button', { name: 'Add', exact: true }).click(); await hand.calm(); await page.waitForTimeout(200); await picture(`finance-${kind}`)
      if (kind === 'bridge') { const before = await hand.count(); await page.getByRole('checkbox', { name: 'Up', exact: true }).click(); await hand.calm(); test(await hand.count() === before + 1 && (await last()).edit === 'setFinanceParts', 'a bar becomes a total') } else { await pick('From', '2'); const e = await last(); test(e.edit === 'setFinanceParts' && e.growth.from === 2, 'the growth arrow begins later') }
    }
    await picture('finance-end')
  } },
]
