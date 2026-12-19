import { spawnSync } from 'node:child_process'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { isRefusal } from '@office/core'
import { joinedTypes, picturePainter } from '@office/server'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { writtenAgain } from './single-edits.ts'

it('F06 release fails for a missing page, exchanged numbers or a skipped input even after a match', async () => {
  const type = (await joinedTypes(fontFolder)).find((item) => item.name === 'deck'), painter = await picturePainter(fontFolder)
  if (type === undefined) throw new Error('No deck')
  const folder = mkdtempSync(join(tmpdir(), 'page-proof-'))
  try {
    let file = type.open(type.empty('Numbers'))
    let next = 0
    const add = (title: string, body: string): void => {
      const done = file.request([{ edit: 'addSlide', layout: 'Title and Content', where: 'end', title, texts: [body] }], { ids: { next: () => `made${++next}n` }, author: 'u_1', authorName: 'Ann', now: '2026-12-19T09:00:00.000Z', upload: () => undefined, linked: () => undefined, source: () => undefined }, { now: '2026-12-19T09:00:00', fresh: 'no' })
      if ('refusal' in done) throw new Error(done.refusal.message)
    }
    const save = async (name: string): Promise<void> => {
      const pages = file.pages(undefined, 'Page')
      if (isRefusal(pages)) throw new Error(pages.message)
      const drawn = await painter.pdf(pages, 'Page')
      if (isRefusal(drawn)) throw new Error(drawn.message)
      writeFileSync(join(folder, name + '.pptx.pdf'), drawn.bytes)
    }
    add('111', '222')
    const original = writtenAgain(type, file)
    for (const name of ['same', 'short', 'skip']) writeFileSync(join(folder, name + '.pptx'), original)
    await save('same')
    add('333', '444')
    await save('short')
    file = type.open(type.empty('Numbers'))
    add('222', '111')
    writeFileSync(join(folder, 'swapped.pptx'), original)
    await save('swapped')
    const run = (...names: string[]) => spawnSync(process.execPath, ['packages/checks/run/page-scores.mjs', ...names.map((name) => join(folder, name + '.pptx'))], { env: { ...process.env, REFERENCE: folder, RELEASE: 'yes' }, encoding: 'utf8' })
    const good = run('same')
    expect(good.status, good.stdout + good.stderr).toBe(0)
    for (const [name, reason] of [['short', '1 pages, 2'], ['swapped', 'labels changed places'], ['skip', 'no pages to compare']] as const) {
      const bad = run('same', name)
      expect.soft(bad.stdout).toContain(reason)
      expect.soft(bad.status, bad.stdout).toBe(1)
    }
  } finally { rmSync(folder, { recursive: true, force: true }) }
}, 120_000)
