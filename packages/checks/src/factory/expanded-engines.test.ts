import { expect, it } from 'vitest'
import { commands } from '../../factory/expanded/commands.ts'
import { titlesIn } from '../../factory/release/all-tests.ts'
import { ourRepository } from './small-repository.ts'

it('M04 discovers all frame and record commands alongside the existing edit families', () => {
  const names = commands().map(one => one.operation)
  expect(names.filter(name => name.startsWith('board.edit.')).sort()).toEqual(['addFrame', 'lockFrame', 'moveFrame', 'renameFrame', 'reparentFrame'].map(name => 'board.edit.' + name))
  expect(names.filter(name => name.startsWith('records.edit.')).sort()).toEqual(['addRecord', 'createTable', 'deleteRecord', 'setField'].map(name => 'records.edit.' + name))
})

it('M04 discovers capability cases written with the Vitest test alias before running them', async () => {
  const titles = await titlesIn(ourRepository)
  expect(titles.some(one => one.file === 'packages/table/src/file/records.test.ts' && one.title.includes('[cap:RT-41]'))).toBe(true)
})
