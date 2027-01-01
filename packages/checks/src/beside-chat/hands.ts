import type { Page } from 'playwright-core'
import { expect } from 'vitest'
import { Schema } from 'effect'
import { listIn, type Caller } from '../server/test-office.ts'

const Any = Schema.Record(Schema.String, Schema.Unknown)
export async function until<T>(read: () => Promise<T>, expected: unknown, seconds = 20): Promise<void> {
  await expect.poll(() => read(), { timeout: seconds * 1_000, interval: 60 }).toEqual(expected)
}
export const cellsOf = async (who: Caller, id: string, place: string): Promise<readonly unknown[]> =>
  listIn(await who.read(id, { place }), 'cells', Schema.Array(Any)).map((row) =>
    row.map((cell) => cell['value'] ?? null),
  )
export async function toCell(page: Page, place: string): Promise<void> {
  const box = page.getByLabel('Go to a cell or a name'),
    refused = page.getByRole('dialog', { name: 'That cannot be done' }),
    withinReach = (): Promise<void> => box.click({ trial: true })
  await page.addLocatorHandler(refused, () => page.keyboard.press('Escape'))
  await withinReach()
  await box.fill(place)
  await box.press('Enter')
  await withinReach()
  await page.removeLocatorHandler(refused)
}
export class Gate {
  #open: (() => void) | undefined
  forget(): void {
    this.#open = undefined
  }
  readonly wait = (): Promise<void> =>
    new Promise((go) => {
      this.#open = go
    })
  async pass(): Promise<void> {
    await until(() => Promise.resolve(this.#open !== undefined), true)
    this.#open?.()
    this.#open = undefined
  }
}
export const tabs = (page: Page): Promise<readonly string[]> =>
  page
    .getByRole('navigation', { name: 'Open files' })
    .locator('.ao-open-name')
    .evaluateAll((all) =>
      all.map((one) => `${one.textContent}${one.querySelector('.ao-mark') === null ? '' : ' (changed)'}`),
    )
export const isShown = (page: Page): Promise<string> => page.locator('.ao-open-tab[data-here="yes"]').innerText()
export const saved = async (page: Page): Promise<void> => {
  await page.getByRole('status', { name: 'Everything is saved on the server' }).waitFor()
}
export async function settled(page: Page): Promise<void> {
  let before = ''
  await until(async () => {
    const now = JSON.stringify(await page.locator('.pdf-sheet').first().boundingBox())
    const isStill = now === before
    before = now
    return isStill
  }, true)
}
export async function openTools(page: Page): Promise<void> {
  await page.getByRole('button', { name: 'All tools', exact: true }).click()
  await settled(page)
}
