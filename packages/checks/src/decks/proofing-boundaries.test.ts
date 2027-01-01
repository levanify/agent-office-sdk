import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot } from '@office/deck'
import { child, everyElement, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { asFile, changedFile, filled, TryDeck } from './try-deck.ts'

const place = 'Proofing en-US of Slide 1'
const at = 'Slide 1/Content Placeholder 2'
const view = (file: TryDeck, address = place) =>
  read(file.deck, { what: 'object', place: address, role: 'editor', limit: 50, after: undefined })
const details = Schema.Struct({
  from: Schema.Finite,
  to: Schema.Finite,
  was: Schema.String,
  original: Schema.String,
  replacement: Schema.String,
})

it('D07 excludes foreign-language, unchecked and hyperlinked runs and rejects cross-run edits into a protected segment [cap:SL-15] [cap:CMD-DECK-APPLY-PROOFING]', () => {
  const source = filled()
  source.does(
    { edit: 'setText', at, text: 'Teh plan and teh cost' },
    { edit: 'setHyperlink', at, part: { find: 'Teh' }, to: 'https://example.com/plan' },
  )
  const bytes = changedFile(asFile(source.deck), (path, xml) =>
    path === source.deck.slides[0]?.path
      ? xml.replace(
          '<a:t> plan and teh cost</a:t>',
          '<a:t> plan and teh cost</a:t></a:r><a:r><a:rPr lang="de-DE"/><a:t> teh </a:t></a:r><a:r><a:rPr noProof="1"/><a:t>teh</a:t>',
        )
      : xml,
  )
  const file = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  const body = () => child(file.shapes(1).find((s) => s.name === 'Content Placeholder 2')?.element, 'p:txBody')
  expect(textOf(body())).toBe('Teh plan and teh cost teh teh')
  const result = view(file)
  if (isRefusal(result)) throw Error(result.message)
  expect(result.objects).toHaveLength(1)
  const { was, from, to, replacement } = Schema.decodeUnknownSync(details)(
    JSON.parse(result.objects?.[0]?.text ?? 'null'),
  )
  expect([from, to, replacement]).toEqual([13, 16, 'the'])
  const edit = { edit: 'applyProofing', at, language: 'en-US', was }
  const before = file.save()
  for (const [start, end] of [
    [0, 3],
    [12, 25],
    [22, 25],
    [26, 29],
  ]) {
    expect(file.tries({ ...edit, fixes: [{ from: start, to: end, replacement }] })).toMatchObject({
      refused: 'invalid',
    })
    expect(file.save()).toEqual(before)
  }
  file.does({ ...edit, fixes: [{ from, to, replacement }] })
  expect(textOf(body())).toBe('Teh plan and the cost teh teh')
  const kept = body()
  if (!kept) throw Error('Missing content')
  expect([...everyElement(kept)].filter((n) => n.name === 'a:hlinkClick')).toHaveLength(1)
})
it('D07 rejects partial signs, reversed spans, unsupported language and a failed batch without committing any corrections [cap:SL-15] [cap:CMD-DECK-APPLY-PROOFING]', () => {
  const file = filled()
  file.does({ edit: 'setText', at, text: 'Teh 🦊 gets teh food.' })
  const result = view(file)
  if (isRefusal(result)) throw Error(result.message)
  const { was, from, to, replacement } = Schema.decodeUnknownSync(details)(
    JSON.parse(result.objects?.[0]?.text ?? 'null'),
  )
  const edit = { edit: 'applyProofing', at, language: 'en-US', was, fixes: [{ from, to, replacement }] }
  const before = file.save()
  for (const fix of [
    { from: 4, to: 5 },
    { from: 5, to: 6 },
    { from: 8, to: 7 },
    { from: 3, to: 3 },
  ])
    expect(file.tries({ ...edit, fixes: [{ ...fix, replacement }] })).toMatchObject({ refused: 'invalid' })
  expect(file.tries({ ...edit, language: 'es-ES' })).toMatchObject({ refused: 'invalid' })
  expect(view(file, 'Proofing es-ES of Slide 1')).toMatchObject({ refused: 'invalid' })
  expect(view(file, 'Proofing en-US of Slide 1/Title 1')).toMatchObject({ refused: 'invalid' })
  expect(file.tries({ edit: 'setNotes', slide: 'Slide 1', text: 'Change' }, { ...edit, fixes: [] })).toMatchObject({
    refused: 'invalid',
  })
  expect(file.tries(edit, { ...edit, at: 'Slide 2/Missing' })).toMatchObject({ refused: 'invalid' })
  expect(file.save()).toEqual(before)
})
