import { busy, framesJudged, gapsInSteps, load } from './frames-judged.mjs'

const middle = (list) => [...list].sort((a, b) => a - b)[Math.floor(list.length / 2)] ?? 0, late = (list) => [...list].sort((a, b) => a - b)[Math.floor(list.length * 0.95)] ?? 0, shown = (n) => n.toFixed(1)
export const speedScenarios = [
  { name: 'E05 speed with 150 slides', open: 'long', async go(hand, test, picture, unsure) {
    const { page } = hand, steps = 180, soon = (good, says) => { if (!good && busy()) unsure(`${says}. The computer was busy with something else (${load()})`); else test(good, says) }
    const smooth = async (what, go, begin) => { const { verdict, says } = await framesJudged(page, go, { begin }); if (verdict === 'not decided') unsure(`${what}: ${says}. The computer was busy with something else (${load()})`); else test(verdict === 'good', `${what}: ${says}`) }
    await hand.settled(); const spot = (await hand.said(1)).find((s) => s.kind !== 'text' && s.width > 0 && s.width < 400 && s.text !== 'Part 1'), [x, y] = await hand.at(spot.x + spot.width / 2, spot.y + spot.height / 2)
    await page.mouse.click(x, y); await page.mouse.move(x, y); await page.mouse.down(); const before = await hand.count()
    await page.evaluate(([fromX, fromY]) => { globalThis.dragged = document.elementFromPoint(fromX, fromY) }, [x, y])
    await smooth('dragging a shape', () => gapsInSteps(page, (i, [fromX, fromY]) => { globalThis.dragged.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: fromX + i % 180, clientY: fromY + Math.sin(i / 9) * 60, pointerId: 1, isPrimary: true, buttons: 1 })) }, [x, y], steps))
    await picture('long'); await page.mouse.move(x + 90, y + 20); await page.mouse.up(); await hand.calm(); test(await hand.count() === before + 1, 'the drag was one edit')
    await smooth('scrolling the strip', () => gapsInSteps(page, () => { document.querySelector('.ao-strip').scrollTop += 70 }, null, steps), () => page.evaluate(() => { document.querySelector('.ao-strip').scrollTop = 0 }))
    await page.waitForTimeout(300); await picture('long-strip'); await page.locator('.ao-slide-keys').focus(); await hand.press('Escape Home'); await page.evaluate(() => { document.querySelector('.ao-strip').scrollTop = 0 })
    const turned = await page.evaluate(async () => { const took = []; for (let i = 0; i < 40; i++) { const from = performance.now(); document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key: 'PageDown', code: 'PageDown', bubbles: true, cancelable: true })); await new Promise((next) => requestAnimationFrame(() => { const port = new MessageChannel(); port.port1.onmessage = next; port.port2.postMessage('') })); took.push(performance.now() - from) } return took })
    soon(late(turned) < 60, `a new slide is there after ${shown(middle(turned))} ms, late ones ${shown(late(turned))} ms, now ${await hand.number()}`)
    await hand.press('Home Tab F2'); await page.evaluate(() => { globalThis.times = []; document.addEventListener('keydown', () => { const from = performance.now(); requestAnimationFrame(() => { const port = new MessageChannel(); port.port1.onmessage = () => { globalThis.times.push(performance.now() - from) }; port.port2.postMessage('') }) }, true) })
    await page.keyboard.type('Forty letters typed into a title of this', { delay: 30 }); const typed = await page.evaluate(() => globalThis.times); soon(late(typed) < 34, `a letter is drawn after ${shown(middle(typed))} ms, late ones ${shown(late(typed))} ms`); await hand.type(' ')
  } },
]
