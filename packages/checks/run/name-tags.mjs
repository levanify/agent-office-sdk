export async function nameGoes(page, { canvas, here, there }, test) {
  const ben = { id: 'u_ben', name: 'Ben', colour: '#c2410c', connection: 'ben' }
  const tell = (place) => page.evaluate(([who, at]) => { globalThis.host.others([{ ...who, place: at }]) }, [ben, place])
  const inked = async () => { const { x, y, width, height } = await page.locator(canvas).boundingBox(), shot = (await page.screenshot({ clip: { x, y, width, height } })).toString('base64'); return page.evaluate(async (text) => { const image = await createImageBitmap(await (await fetch(`data:image/png;base64,${text}`)).blob()), pen = new OffscreenCanvas(image.width, image.height).getContext('2d'); pen.drawImage(image, 0, 0); const { data } = pen.getImageData(0, 0, image.width, image.height); let n = 0; for (let i = 0; i < data.length; i += 4) if (Math.abs(data[i] - 0xc2) < 8 && Math.abs(data[i + 1] - 0x41) < 8 && Math.abs(data[i + 2] - 0x0c) < 8) n++; return n }, shot) }
  await page.evaluate((at) => { const pen = CanvasRenderingContext2D.prototype, on = document.querySelector(at), { stroke, fillRect } = pen, frames = globalThis.paintedFrames = new Set(), seen = (one) => { if (one.canvas === on) frames.add(document.timeline.currentTime) }; pen.stroke = function (...how) { seen(this); return stroke.apply(this, how) }; pen.fillRect = function (...box) { seen(this); return fillRect.apply(this, box) } }, canvas)
  let named = 0
  for (let i = 0; i < 4; i++) { const from = Date.now(); await tell(here); await page.waitForTimeout(400); named = await inked(); if (Date.now() - from < 2_700) break; await tell(there); await page.waitForTimeout(50) }
  await page.evaluate(() => { globalThis.paintedFrames.clear() })
  await page.waitForTimeout(3_300); const framed = await inked(), frames = await page.evaluate(() => globalThis.paintedFrames.size)
  test(framed > 40 && named > framed * 1.2, `The name at the place of another person goes after three seconds and the frame stays: ${named} points of their colour, then ${framed}`); test(frames === 1, `It costs one picture: ${frames}`)
  await tell(here); await page.waitForTimeout(300); const still = await inked(); test(Math.abs(still - framed) < 9, `It stays away while the person does nothing: ${still}`)
  await tell(there); await page.waitForTimeout(300); const again = await inked(); test(again > named / 2, `It comes back when the person goes somewhere else: ${again}`)
  await page.evaluate(() => { globalThis.host.others([]) }); await page.waitForTimeout(200); test(await inked() < 9, 'Nothing is left when the person leaves')
}
