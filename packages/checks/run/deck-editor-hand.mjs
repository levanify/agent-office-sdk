export const apple = process.platform === 'darwin', mod = apple ? 'Meta' : 'Control'
export const quiet = (page) => page.evaluate(async () => { const frame = () => new Promise((go) => requestAnimationFrame(go)); for (let i = 0; i < 400 && globalThis.host.view().waiting > 0; i++) await new Promise((go) => setTimeout(go, 5)); await frame(); await frame() })
const fewPixels = 60, clearly = 48, apart = (page, a, b) => page.evaluate(async ([both, clearly]) => {
  const [one, two] = await Promise.all(both.map(async (text) => { const image = await createImageBitmap(await (await fetch(`data:image/png;base64,${text}`)).blob()), { width, height } = image, context = new OffscreenCanvas(width, height).getContext('2d'); context.drawImage(image, 0, 0); return context.getImageData(0, 0, width, height) }))
  let count = one.data.length === two.data.length ? 0 : Infinity
  for (let i = 0; i < one.data.length; i += 4) if (Math.max(...[0, 1, 2].map((c) => Math.abs(one.data[i + c] - two.data[i + c]))) > clearly) count++
  return count
}, [[a.toString('base64'), b.toString('base64')], clearly])
export class Hand {
  constructor(page, errors = []) { this.page = page; this.errors = errors }
  async at(x, y) {
    const box = await this.page.locator('.ao-slide-area').boundingBox(), { width, height } = await this.page.evaluate(() => globalThis.host.view().reader.size), scale = Math.min((box.width - 56) / width, (box.height - 72) / height)
    return [box.x + (box.width - width * scale) / 2 + x * scale, box.y + (box.height - height * scale) / 2 + y * scale]
  }
  async click(x, y, how) { await this.page.mouse.click(...await this.at(x, y), how); await this.calm() }
  async drag(from, to, { steps = 8, keys = [], hold = false } = {}) {
    await this.page.mouse.move(...await this.at(...from)); await this.page.mouse.down()
    for (const key of keys) await this.page.keyboard.down(key)
    await this.page.mouse.move(...await this.at(...to), { steps })
    if (hold) return
    await this.page.mouse.up()
    for (const key of keys) await this.page.keyboard.up(key)
    await this.calm()
  }
  async press(list) { for (const key of list.split(' ')) await this.page.keyboard.press(key.replace('Mod', mod)); await this.calm() }
  async type(text) { await this.page.keyboard.type(text); await this.page.waitForFunction(() => !['Saving', 'Not saved yet'].includes(document.querySelector('.ao-status-word').textContent), undefined, { timeout: 4000 }).catch(() => undefined); await this.calm() }
  async button(name) { await this.page.getByRole('button', { name, exact: true }).first().click(); await this.calm() }
  async item(menu, name) { await this.button(menu); await this.page.getByRole('menuitem', { name }).or(this.page.getByRole('menuitemcheckbox', { name })).locator('visible=true').first().click(); await this.calm() }
  async field(label, value) { const box = this.page.getByRole('textbox', { name: label, exact: true }).first(); await box.fill(value); await box.press('Enter'); await this.calm() }
  calm() { return quiet(this.page) }
  said(slide = 1) { return this.page.evaluate((n) => globalThis.said(n), slide) }
  async one(name, slide = 1) { const all = await this.said(slide); return all.find((s) => s.name === name) }
  received(from = 0) { return this.page.evaluate((n) => globalThis.host.received.slice(n).flatMap((r) => r.edits), from) }
  async count() { return this.page.evaluate(() => globalThis.host.received.length) }
  async number() { const { text } = await this.page.evaluate(() => ({ text: document.querySelector('.ao-slide-count').textContent })); return Number(/Slide (\d+)/.exec(text)?.[1] ?? 0) }
  async chosen() { return this.page.evaluate(() => globalThis.document.querySelector('.ao-slide-keys').getAttribute('aria-label')) }
  async settled() { await this.page.waitForTimeout(700); await this.calm() }
  async same(asBefore = async () => undefined) {
    const panel = this.page.getByRole('button', { name: 'Close', exact: true }); if (await panel.count() > 0) await panel.first().click()
    await this.press('Escape Escape Escape Escape'); await this.page.mouse.move(4, 4); await this.settled()
    const equal = await this.page.evaluate(() => { const strip = (deck) => deck.slides.map((s) => JSON.stringify(deck.tree(s.path))).join('\n'); return strip(globalThis.host.view().reader) === strip(globalThis.host.server()) })
    if (!equal) return 'the page and the server hold different slides'
    const n = await this.number(), shot = async () => { await this.page.evaluate(() => document.activeElement?.blur()); await this.calm(); const { x, y, width, height } = await this.page.locator('.ao-slide-area').boundingBox(); return this.page.screenshot({ clip: { x, y, width, height } }) }, strip = () => this.page.locator('.ao-strip').screenshot()
    const before = await shot(), small = await strip()
    await this.page.evaluate((slide) => { globalThis.openAgain(slide === 0 ? undefined : `Slide ${slide}`) }, n)
    await this.page.waitForTimeout(500); await asBefore(); await this.settled()
    if (!before.equals(await shot())) { this.differ = [before, await shot()]; return 'the slide drawn after small steps is not the slide drawn anew' }
    const again = await strip()
    if (!small.equals(again) && await apart(this.page, small, again) > fewPixels) { this.differ = [small, again]; return 'the small pictures are not the ones drawn anew' }
    return undefined
  }
}
