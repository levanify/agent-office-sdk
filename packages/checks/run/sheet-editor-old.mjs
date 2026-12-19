// A person says that an old number still holds: at the mark of the cell, in the menu of chosen cells, and not as a reader.
import { writtenWorkbook } from '../../sheet/src/calculator/written-workbook.ts'
import { saveSnapshot } from '../../sheet/src/file/snapshot.ts'

const cells = { A1: 1, A2: 2, A3: 3, B1: { formula: '=_xll.PRICE(A1)', saved: 5 }, B2: { formula: '=_xll.PRICE(A2)', saved: 8 }, B3: { formula: '=_xll.PRICE(A3)' }, C1: { formula: '=B1*2', saved: 11 } }
export const withAddIn = () => `data:application/octet-stream;base64,${Buffer.from(saveSnapshot(writtenWorkbook({ sheets: { Plan: cells } }))).toString('base64')}`
export const oldNumbers = ({ test, goTo, quiet }) => async (page) => {
  const state = (row, column) => page.evaluate(([r, c]) => { const [on] = globalThis.host.server().sheets; return on.cell(on.rows.keyAt(r), on.columns.keyAt(c))?.result?.state }, [row, column])
  const states = async () => (await Promise.all([state(1, 2), state(2, 2), state(3, 2), state(1, 3)])).join(), canvas = await page.locator('.ao-grid-scroll').boundingBox()
  const at = (row, column) => ({ x: canvas.x + 44 + 64 * (column - 1) + 30, y: canvas.y + 22 + 20 * (row - 1) + 10 }), over = async (row, column) => { const { x, y } = at(row, column); await page.mouse.move(x + 3, y + 1); await page.mouse.move(x, y); await page.waitForTimeout(120) }
  const told = async () => (await page.locator('.ao-explained').count()) === 0 ? '' : (await page.locator('.ao-explained').innerText()).replaceAll('\n', ' '), yes = page.locator('.ao-explained').getByRole('button', { name: /still holds/ }), item = page.getByRole('menuitem', { name: /still hold/ })
  const ask = async (row, column) => { const { x, y } = at(row, column); await page.mouse.click(x, y, { button: 'right' }); await page.waitForTimeout(150) }
  const before = await states(); test(before === 'may_be_old,may_be_old,missing,may_be_old', `The file opens with numbers that may be old: ${before}`)
  await over(1, 3); test(/rests on other numbers/.test(await told()) && await yes.count() === 0, `A number that rests on an old one only says so: ${await told()}`)
  await over(3, 2); test(await yes.count() === 0, `A missing number cannot stand: ${await told()}`)
  await ask(3, 1); test(await item.count() === 0, 'The menu offers nothing where no number is old'); await page.keyboard.press('Escape')
  await page.evaluate(() => { globalThis.host.becomes('viewer') }); await page.waitForTimeout(80); await over(1, 2); const reader = await told(); await page.mouse.move(5, 5); await ask(1, 2)
  test(/may be old/.test(reader) && await yes.count() === 0 && await item.count() === 0, `A reader is told, and is asked nothing: ${reader}`); await page.keyboard.press('Escape')
  await page.evaluate(() => { globalThis.host.becomes('owner') }); await page.waitForTimeout(80)
  await over(1, 2); const box = await yes.boundingBox(); await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2, { steps: 12 }); await page.waitForTimeout(120); test(await yes.count() === 1 && /B1/.test(await yes.innerText()), 'The pointer reaches the button at the mark'); await yes.click(); await quiet(page); await page.waitForTimeout(150)
  const one = await states(); test(one === 'saved,may_be_old,missing,calculated', `One number stands, and what rests on it is worked out: ${one}`)
  await page.mouse.move(5, 5); await over(1, 2); const signed = await told(), day = new Date().toISOString().slice(0, 10); test(signed.includes('Ada') && signed.includes(day) && await yes.count() === 0, `The cell shows who said it, and when: ${signed}`)
  await page.evaluate(() => { globalThis.host.other([{ edit: 'setCells', at: 'Plan!A1', values: [[9]] }]) }); await quiet(page); await page.mouse.move(5, 5); await over(1, 2)
  test(await state(1, 2) === 'out_of_date' && !(await told()).includes('Ada') && await yes.count() === 1, `After a change the words of Ada are gone, and it may be said again: ${await told()}`)
  await goTo(page, 'A1:C3'); await ask(2, 2); const says = (await item.allInnerTexts()).join(); await item.first().click(); await quiet(page); await page.waitForTimeout(150)
  const all = await states(); test(/2 numbers/.test(says) && all === 'saved,saved,missing,calculated', `The menu lets all of a range stand, "${says}": ${all}`)
  await page.evaluate(() => { globalThis.host.other([{ edit: 'setCells', at: 'Plan!A1', values: [[10]] }]) }); await quiet(page); await page.mouse.move(5, 5); await ask(1, 2)
  await page.evaluate(() => { globalThis.host.other([{ edit: 'setCells', at: 'Plan!B1', values: [[77]], linksMayGo: true }]) }); await page.waitForTimeout(100)
  if (await item.count() > 0) await item.first().click(); await page.waitForTimeout(400)
  const typed = await page.evaluate(() => { const [on] = globalThis.host.server().sheets; return on.cell(on.rows.keyAt(1), on.columns.keyAt(2)) }); test(typed?.typed === 77, `A number that somebody typed while the menu was open stays: ${typed?.typed}`)
}
