import { expect, it } from 'vitest'
import { commands } from '../../factory/expanded/commands.ts'
import { titlesIn } from '../../factory/release/all-tests.ts'
import { ourRepository } from './small-repository.ts'

it('M04 discovers all frame and record commands alongside the existing edit families', () => {
  const names = commands().map((one) => one.operation)
  expect(names.filter((name) => name.startsWith('board.edit.')).sort()).toEqual(
    [
      'addBranch',
      'addComment',
      'addFrame',
      'arrangeFrames',
      'bindRecords',
      'bindSheet',
      'connectFrames',
      'deleteComment',
      'drawStroke',
      'editComment',
      'hideFrame',
      'importDiagram',
      'importFlow',
      'insertDiagram',
      'insertPicture',
      'lockFrame',
      'moveBranch',
      'moveFrame',
      'plotBoardTable',
      'reconnectFrames',
      'renameFrame',
      'reparentFrame',
      'replyToComment',
      'resizeBoardRow',
      'resizeLane',
      'resizePicture',
      'resolveComment',
      'setBoardCell',
      'setBoardTable',
      'setCalendar',
      'setInkPoint',
      'stackFrame',
      'styleFrame',
    ].map((name) => 'board.edit.' + name),
  )
  expect(names.filter((name) => name.startsWith('records.edit.')).sort()).toEqual(
    [
      'addComment',
      'addRecord',
      'collapseRecord',
      'createForm',
      'createRelation',
      'createTable',
      'deleteComment',
      'deleteRecord',
      'editComment',
      'freezeBaseline',
      'moveRecord',
      'renameOption',
      'replyToComment',
      'resolveComment',
      'reviseForm',
      'setCalculations',
      'setDependencies',
      'setField',
      'setLinks',
      'submitForm',
      'syncRecord',
    ].map((name) => 'records.edit.' + name),
  )
})

it('M04 discovers capability cases written with the Vitest test alias before running them', async () => {
  const titles = await titlesIn(ourRepository)
  expect(
    titles.some((one) => one.file === 'packages/table/src/file/records.test.ts' && one.title.includes('[cap:RT-41]')),
  ).toBe(true)
})

it('M04 rejects an installed command with no independent behavioral claim even while its parent is on hold', async () => {
  const { assess } = await import('../../factory/expanded/assess.ts')
  const audit = assess({
    specs: [
      { id: 'BO-02', parents: [], required: ['behavior'] },
      { id: 'CMD-BOARD-ADD-FRAME', parents: ['BO-02'], required: ['behavior'] },
    ],
    claims: [],
    files: new Map(),
    changed: [],
    titles: [],
    ran: undefined,
  })
  expect(audit.errors).toEqual(['CMD-BOARD-ADD-FRAME missing behavioral claim'])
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
