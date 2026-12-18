const middle = (list) => [...list].sort((a, b) => a - b)[Math.floor(list.length / 2)] ?? 0, late = (list) => [...list].sort((a, b) => a - b)[Math.floor(list.length * 0.95)] ?? 0, shown = (n) => n.toFixed(1)
const framesWhile = (page, go) => page.evaluate(async (source) => {
  const frame = () => new Promise((next) => requestAnimationFrame(next)), took = [], worked = [], step = new Function('i', source)
  await frame(); await frame()
  let last = performance.now()
  for (let i = 0; i < 180; i++) { const from = performance.now(); step(i); await new Promise((next) => { const port = new MessageChannel(); requestAnimationFrame(() => { port.port1.onmessage = next; port.port2.postMessage('') }) }); worked.push(performance.now() - from); const now = performance.now(); took.push(now - last); last = now }
  return { took, worked }
}, go)
export const speedScenarios = [
  { name: 'E05 speed with 150 slides', open: 'long', async go(hand, test, picture) {
    const { page } = hand, say = (what, { took, worked }) => { test(middle(took) < 17.5 && late(took) < 34, `${what}: frames ${shown(middle(took))} ms in the middle, ${shown(late(took))} ms late ones, ${took.filter((t) => t > 25).length} of ${took.length} missed (from change to drawn ${shown(middle(worked))} ms)`) }
    await hand.settled(); const spot = (await hand.said(1)).find((s) => s.kind !== 'text' && s.width > 0 && s.width < 400 && s.text !== 'Part 1'), [x, y] = await hand.at(spot.x + spot.width / 2, spot.y + spot.height / 2)
    await page.mouse.click(x, y); await page.mouse.move(x, y); await page.mouse.down(); const before = await hand.count()
    const dragged = await page.evaluate(async ([fromX, fromY]) => {
      const frame = () => new Promise((next) => requestAnimationFrame(next)), took = [], worked = [], on = document.elementFromPoint(fromX, fromY)
      await frame(); await frame()
      let last = performance.now()
      for (let i = 0; i < 180; i++) { const from = performance.now(); on.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: fromX + i, clientY: fromY + Math.sin(i / 9) * 60, pointerId: 1, isPrimary: true, buttons: 1 })); await frame(); const now = performance.now(); worked.push(now - from); took.push(now - last); last = now }
      return { took, worked }
    }, [x, y])
    say('dragging a shape', dragged); await picture('long'); await page.mouse.move(x + 90, y + 20); await page.mouse.up(); await hand.calm(); test(await hand.count() === before + 1, 'the drag was one edit')
    say('scrolling the strip', await framesWhile(page, "document.querySelector('.ao-strip').scrollTop += 70"))
    await page.waitForTimeout(300); await picture('long-strip'); await page.locator('.ao-slide-keys').focus(); await hand.press('Escape Home'); await page.evaluate(() => { document.querySelector('.ao-strip').scrollTop = 0 })
    const turned = await page.evaluate(async () => { const took = []; for (let i = 0; i < 40; i++) { const from = performance.now(); document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key: 'PageDown', code: 'PageDown', bubbles: true, cancelable: true })); await new Promise((next) => requestAnimationFrame(() => { const port = new MessageChannel(); port.port1.onmessage = next; port.port2.postMessage('') })); took.push(performance.now() - from) } return took })
    test(late(turned) < 60, `a new slide is there after ${shown(middle(turned))} ms, late ones ${shown(late(turned))} ms, now ${await hand.number()}`)
    await hand.press('Home Tab F2'); await page.evaluate(() => { globalThis.times = []; document.addEventListener('keydown', () => { const from = performance.now(); requestAnimationFrame(() => { const port = new MessageChannel(); port.port1.onmessage = () => { globalThis.times.push(performance.now() - from) }; port.port2.postMessage('') }) }, true) })
    await page.keyboard.type('Forty letters typed into a title of this', { delay: 30 }); const typed = await page.evaluate(() => globalThis.times); test(late(typed) < 34, `a letter is drawn after ${shown(middle(typed))} ms, late ones ${shown(late(typed))} ms`); await hand.type(' ')
  } },
]
