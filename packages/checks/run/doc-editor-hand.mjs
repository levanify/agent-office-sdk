export const apple = process.platform === 'darwin', mod = apple ? 'Meta' : 'Control'
export class Hand {
  constructor(page) { this.page = page }
  async calm() { await this.page.evaluate(async () => { const frame = () => new Promise((go) => requestAnimationFrame(go)); for (let i = 0; i < 400 && (globalThis.host.view().waiting > 0 || document.querySelector('.ao-status-word')?.textContent === 'Saving'); i++) await new Promise((go) => setTimeout(go, 5)); await frame(); await frame(); await frame() }) }
  async settled() { await this.page.waitForTimeout(350); await this.calm() }
  async zoom() { return Number(/(\d+)%/.exec(await this.page.locator('.ao-zoom').textContent())[1]) / 100 }
  async at(paragraph, offset) { const zoom = await this.zoom(), spot = await this.page.evaluate(([p, o, z]) => globalThis.spot(p, o, z), [paragraph, offset, zoom]); if (spot === undefined) throw new Error(`Paragraph ${paragraph} has no place on the screen`); return [spot.x, spot.y] }
  async click(paragraph, offset, how) { await this.page.mouse.click(...await this.at(paragraph, offset), how); await this.calm() }
  async choose(paragraph, from, to, last = paragraph) { const a = await this.at(paragraph, from), b = await this.at(last, to); await this.page.mouse.move(a[0], a[1]); await this.page.mouse.down(); await this.page.mouse.move(...b, { steps: 6 }); await this.page.mouse.up(); await this.calm() }
  async drag(from, to, steps = 8) { await this.page.mouse.move(...from); await this.page.mouse.down(); await this.page.mouse.move(...to, { steps }); await this.page.mouse.up(); await this.calm() }
  async press(list) { for (const key of list.split(' ')) await this.page.keyboard.press(key.replace('Mod', mod)); await this.calm() }
  async type(text) { await this.page.keyboard.type(text); await this.page.waitForTimeout(40); await this.saved() }
  async saved() { await this.page.waitForFunction(() => document.querySelector('.ao-status-word')?.textContent !== 'Saving', undefined, { timeout: 4000 }).catch(() => undefined); await this.calm() }
  async button(name, exact = true) { await this.page.getByRole('button', { name, exact }).locator('visible=true').first().click(); await this.calm() }
  async item(menu, name) { await this.button(menu, false); await this.page.getByRole('menuitem', { name, exact: typeof name === 'string' ? undefined : false }).or(this.page.getByRole('menuitemcheckbox', { name })).locator('visible=true').first().click(); await this.calm() }
  async field(label, value) { const box = this.page.getByRole('textbox', { name: new RegExp(`^${label}( pt| %)?$`) }).locator('visible=true').first(); await box.fill(value); await box.press('Enter'); await this.calm() }
  async pick(label, value) { await this.page.getByRole('combobox', { name: label, exact: true }).locator('visible=true').first().selectOption(value); await this.calm() }
  async tick(label) { await this.page.getByRole('checkbox', { name: label }).locator('visible=true').first().click(); await this.calm() }
  texts() { return this.page.evaluate(() => globalThis.texts()) }
  async text(paragraph) { return (await this.texts())[paragraph - 1] }
  received(from = 0) { return this.page.evaluate((n) => globalThis.host.received.slice(n).flatMap((r) => r.edits), from) }
  async last() { return (await this.received()).at(-1) }
  count() { return this.page.evaluate(() => globalThis.host.received.length) }
  other(edits) { return this.page.evaluate((e) => { globalThis.host.other(e) }, edits) }
  shown(text) { return this.page.getByText(text).first().isVisible() }
  async same() {
    const close = this.page.locator('.ao-panel').getByRole('button', { name: 'Close', exact: true }); if (await close.count() > 0) await close.first().click()
    await this.press('Escape Escape Escape'); await this.page.mouse.move(4, 4); await this.settled(); await this.settled()
    const equal = await this.page.evaluate(() => { const strip = (doc) => doc.paths.map((path) => JSON.stringify(doc.tree(path))).join('\n'); return strip(globalThis.host.view().reader) === strip(globalThis.host.server()) })
    if (!equal) return 'the page and the server hold different documents'
    const top = await this.page.evaluate(() => document.querySelector('.ao-doc-scroll').scrollTop), scroll = (y) => this.page.evaluate((to) => { document.querySelector('.ao-doc-scroll').scrollTop = to }, y), shot = async () => { await this.page.evaluate(() => document.activeElement?.blur()); await scroll(top + 90); await this.calm(); await scroll(top); await this.calm(); return this.page.locator('.ao-doc-desk').screenshot() }
    const before = await shot()
    await this.page.evaluate(() => { globalThis.openAgain() }); await this.page.waitForTimeout(500); await this.settled()
    await scroll(top); await this.settled()
    const after = await shot()
    if (!before.equals(after)) { this.differ = [before, after]; return 'the pages drawn after small steps are not the pages drawn anew' }
    return undefined
  }
}
