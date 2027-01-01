import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { assess, record } from '../../factory/expanded/assess.ts'
import { changedSince, exemptions, printOfSources, readExempt, refreshed } from '../../factory/expanded/exempt.ts'
import { bindingErrors } from '../../factory/expanded/proof.ts'

const hash = (letter: string): string => letter.repeat(64),
  old = 'packages/sheet/src/layout/mixing.ts',
  moved = 'packages/sheet/src/calculator/mixing.ts',
  loose = 'packages/doc/src/layout/loose.ts',
  code = 'packages/sheet/src/edits/set-size.ts',
  test = 'packages/checks/src/engines/size.test.ts',
  title = 'S09 sets a size [cap:CMD-SPREADSHEET-SET-SIZE]'
const id = 'CMD-SPREADSHEET-SET-SIZE'
const claim = (change: object = {}) =>
  Schema.decodeUnknownSync(record)({
    id,
    stage: 'partial',
    sources: [
      { path: code, digest: hash('b') },
      { path: moved, digest: hash('d') },
    ],
    tests: [{ file: test, title, digest: hash('e'), covers: ['behavior'] }],
    receipts: [],
    ...change,
  })
const list = {
  decided: '2026-12-23',
  reasons: { older: 'Built before first failures were kept.', moved: 'Rewritten in a new place.' },
  firstFailure: [{ id, reason: 'older' }],
  sameTests: [],
  files: [{ path: loose, digest: hash('c'), reason: 'older' }],
  moved: [{ path: old, digest: hash('a'), now: moved, nowDigest: hash('d'), reason: 'moved' }],
}
const before = new Map([
    [old, hash('a')],
    [code, hash('a')],
  ]),
  files = new Map([
    [code, hash('b')],
    [moved, hash('d')],
    [loose, hash('c')],
    [test, hash('e')],
  ])
function check(
  change: object = {},
  seen: {
    readonly files?: ReadonlyMap<string, string>
    readonly claim?: object
    readonly changed?: readonly string[]
  } = {},
) {
  const claims = [claim(seen.claim)],
    now = seen.files ?? files,
    changed = [old, code, moved, loose, test, ...(seen.changed ?? [])]
  const spared = exemptions(readExempt(JSON.stringify({ ...list, ...change })), {
    known: new Set([id]),
    claims,
    files: now,
    before,
    changed,
  })
  const result = assess({
    specs: [{ id, required: ['behavior'], parents: [] }],
    claims,
    before,
    files: now,
    changed,
    titles: [{ file: test, title }],
    ran: undefined,
    exempt: spared.paths,
  })
  return {
    spared,
    result,
    errors: [...spared.errors, ...result.errors, ...claims.flatMap((one) => bindingErrors(one, changed, [], spared))],
  }
}

it('M04 accepts only listed work without a first failure and never calls it proven [cap:WORK-G1]', () => {
  const { errors, result, spared } = check()
  expect(errors).toEqual([])
  expect(spared.firstFailure).toEqual(new Map([[id, 'Built before first failures were kept.']]))
  expect(spared.paths).toEqual(new Set([loose, old]))
  expect(result.stages.get(id)).toContain('red proof')
  expect(result.phases.get(id)).toMatchObject({ firstFailure: 'missing', release: 'hold' })
  expect(result.ready).toBe(false)
})

it('M04 demands a first failure and a feature again for anything that is not on the list [cap:WORK-G1]', () => {
  expect(check({ firstFailure: [] }).errors).toEqual([id + ' missing red proof for changed work'])
  expect(check({ files: [] }).errors).toEqual([loose + ' needs an expanded specification and linked test'])
  expect(check({ moved: [] }).errors).toEqual([old + ' needs an expanded specification and linked test'])
  const fresh = 'packages/doc/src/layout/fresh.ts'
  expect(check({}, { files: new Map([...files, [fresh, hash('f')]]), changed: [fresh] }).errors).toEqual([
    fresh + ' needs an expanded specification and linked test',
  ])
})

it('M04 brings the error back when a listed file changes after the list was fixed [cap:WORK-G1]', () => {
  const edited = check({}, { files: new Map([...files, [loose, hash('f')]]) }).errors
  expect(edited).toContain(loose + ' changed after it was exempt')
  expect(edited).toContain(loose + ' needs an expanded specification and linked test')
  const returned = check({}, { files: new Map([...files, [old, hash('a')]]) }).errors
  expect(returned).toContain(old + ' unproven move to ' + moved)
  const elsewhere = check({ moved: [{ ...list.moved[0], digest: hash('f') }] }).errors
  expect(elsewhere).toContain(old + ' unproven move to ' + moved)
  const rewritten = check({ moved: [{ ...list.moved[0], nowDigest: hash('f') }] }).errors
  expect(rewritten).toContain(old + ' unproven move to ' + moved)
  const unclaimed = check({}, { claim: { sources: [{ path: code, digest: hash('b') }] } }).errors
  expect(unclaimed).toContain(old + ' unproven move to ' + moved)
  expect(unclaimed).toContain(old + ' needs an expanded specification and linked test')
})

it('M04 refuses an exemption with an unknown feature or reason, an empty reason or a second entry [cap:WORK-G1]', () => {
  const one = list.firstFailure[0]
  expect(check({ firstFailure: [one, { ...one, id: 'SH-999' }] }).errors).toContain('SH-999 is exempt but not claimed')
  expect(check({ firstFailure: [{ ...one, reason: 'other' }] }).errors).toEqual([
    id + ' is exempt for the unknown reason other',
    id + ' missing red proof for changed work',
  ])
  expect(() => check({ reasons: { ...list.reasons, older: ' ' } })).toThrow()
  expect(check({ firstFailure: [one, one] }).errors).toContain(id + ' is exempt twice')
  expect(check({ files: [list.files[0], list.files[0]] }).errors).toContain(loose + ' is exempt twice')
})

it('M04 asks for a changed test unless the feature is listed for that too, and refuses entries that are no longer needed [cap:WORK-G1]', () => {
  const quiet = 'packages/checks/src/engines/quiet.test.ts',
    older = { tests: [{ file: quiet, title: 'S09 sets', digest: hash('e'), covers: ['behavior'] }] }
  expect(check({}, { claim: older }).errors).toContain(id + ' missing changed test')
  expect(() => check({ firstFailure: [{ id, reason: 'older', changedTest: false }] }, { claim: older })).toThrow()
  expect(check({ sameTests: [id] }, { claim: older }).errors).not.toContain(id + ' missing changed test')
  expect(check({ sameTests: [id], firstFailure: [] }, { claim: older }).errors).toContain(
    id + ' may keep its tests only beside an exemption from a first failure',
  )
  expect(check({ sameTests: [id] }).errors).toContain(id + ' has a changed test and needs no exemption')
  const red = { receipts: [{ kind: 'red', report: { path: 'docs/coverage/evidence/a.json', digest: hash('a') } }] }
  expect(check({}, { claim: red }).errors).toContain(id + ' has a first failure and needs no exemption')
  const linked = { sources: [...claim().sources, { path: loose, digest: hash('c') }] }
  expect(check({}, { claim: linked }).errors).toContain(loose + ' is linked and needs no exemption')
})

it('M04 never takes more than the 67 claims, the 14 with unchanged tests and the 747 files that the owner allowed [cap:WORK-G1]', () => {
  const many = (length: number) => Array.from({ length }, (_, at) => ({ id: 'SH-' + String(at), reason: 'older' }))
  const read = (change: object) => () => readExempt(JSON.stringify({ ...list, ...change }))
  expect(read({ firstFailure: many(67) })).not.toThrow()
  expect(read({ firstFailure: many(68) })).toThrow()
  const ids = (length: number) => many(length).map((one) => one.id)
  expect(read({ firstFailure: many(67), sameTests: ids(14) })).not.toThrow()
  expect(read({ firstFailure: many(67), sameTests: ids(15) })).toThrow()
  const loosely = (length: number) =>
    Array.from({ length }, (_, at) => ({ path: 'a' + String(at), digest: hash('c'), reason: 'older' }))
  expect(read({ files: loosely(747) })).not.toThrow()
  expect(read({ files: loosely(748) })).toThrow()
  expect(read({ firstFailure: [{ ...list.firstFailure[0], changedTest: false }] })).toThrow()
})

it('M04 ends an exemption of the move to Effect when its sources change, and renews it only after a judgement [cap:WORK-G1]', () => {
  const reasons = { ...list.reasons, 'effect-feature': 'Moved to Effect.', 'effect-product': 'Moved to Effect.' },
    move = {
      reasons,
      firstFailure: [{ id, reason: 'effect-feature', sources: printOfSources(claim()) }],
      files: [{ path: loose, digest: hash('c'), reason: 'effect-product' }],
    },
    later = {
      sources: [
        { path: code, digest: hash('f') },
        { path: moved, digest: hash('d') },
      ],
    },
    filesLater = new Map([...files, [code, hash('f')], [loose, hash('f')]])
  expect(check(move).errors).toEqual([])
  expect(check({ ...move, firstFailure: [{ id, reason: 'effect-feature' }] }).errors).toContain(
    id + ' changed after it was exempt',
  )
  expect(check(move, { claim: later, files: filesLater }).errors).toEqual(
    expect.arrayContaining([id + ' changed after it was exempt', loose + ' changed after it was exempt']),
  )
  const decision = readExempt(JSON.stringify({ ...list, ...move })),
    now = {
      known: new Set([id]),
      claims: [claim(later)],
      files: filesLater,
      before,
      changed: [old, code, moved, loose],
    }
  expect(changedSince(decision, { claims: [claim()], files })).toEqual([])
  expect(changedSince(decision, now)).toEqual([id, loose])
  expect(changedSince(readExempt(JSON.stringify(list)), now)).toEqual([])
  expect(changedSince(refreshed(decision, now), now)).toEqual([])
})
