import { expect, it } from 'vitest'
import { titlesIn } from '../../factory/release/all-tests.ts'
import { ourRepository } from './small-repository.ts'

it('M04 discovers capability cases written with the Vitest test alias before running them', async () => {
  const titles = await titlesIn(ourRepository)
  expect(
    titles.some((one) => one.file === 'packages/office-addins/src/excel/fields.test.ts' && one.title.includes('[cap:')),
  ).toBe(true)
})

it('M04 rejects an installed command with no independent behavioral claim even while its parent is on hold', async () => {
  const { assess } = await import('../../factory/expanded/assess.ts')
  const audit = assess({
    specs: [
      { id: 'PD-02', parents: [], required: ['behavior'] },
      { id: 'CMD-PDF-BATES', parents: ['PD-02'], required: ['behavior'] },
    ],
    claims: [],
    files: new Map(),
    changed: [],
    titles: [],
    ran: undefined,
  })
  expect(audit.errors).toEqual(['CMD-PDF-BATES missing behavioral claim'])
})

it('M04 tracks both Office manifests as product inputs before add-in packaging', async () => {
  const inventory = await import('../../factory/expanded/verify.ts')
  expect(inventory).toHaveProperty('snapshot')
  const result = await inventory.snapshot(ourRepository)
  for (const name of ['excel.xml', 'powerpoint.xml']) {
    const path = 'packages/office-addins/' + name
    expect(result.changed).toContain(path)
    expect(result.files.get(path)).toMatch(/^[a-f0-9]{64}$/)
  }
})
