import { isRefusal } from '@office/core'
import { openSnapshot, readOffice, snapshotFor, writeOffice } from '@office/deck'
import { bytesOfText, checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText, withSlide } from './known-decks.ts'
import { asFile, changedFile, filled, partsWith, TryDeck } from './try-deck.ts'

const control = 'ppt/activeX/activeX1.xml'
const data = 'ppt/activeX/activeX1.bin'
const marker = 'Inert test data'
const notice = 'This file contains ActiveX controls. They are preserved and never run'
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/control'

function sample(macro: boolean) {
  const original = filled()
  const first = original.deck.slides[0]
  if (first === undefined) throw Error('Missing slide')
  const file = OfficePackage.open(asFile(original.deck))
  file.setBytes(data, bytesOfText(marker), 'application/vnd.ms-office.activeX')
  const binary = file.relate(
    control,
    'http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary',
    data,
  )
  file.setBytes(
    control,
    bytesOfText(
      `<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${binary}"/>`,
    ),
    'application/vnd.ms-office.activeX+xml',
  )
  const id = file.relate(first.path, rel, control)
  const slide = withSlide(file.save(), 1, (xml) =>
    xml.replace('</p:cSld>', `<p:controls><p:control name="Private label" r:id="${id}"/></p:controls></p:cSld>`),
  )
  return macro
    ? changedFile(slide, (p, text) =>
        p === '[Content_Types].xml'
          ? text.replace(
              'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
              'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
            )
          : text,
      )
    : slide
}

function opened(bytes: Uint8Array, name: string) {
  const result = readOffice(bytes, name)
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('F01 F05 keeps inactive controls through a slide edit, undo, redo and full PPTM reopen [cap:SL-60]', () => {
  const input = sample(true)
  const file = new TryDeck(opened(input, 'test.pptm').snapshot)
  const done = file.does({ edit: 'setText', at: 'Slide 1/Title 1', text: 'Revised' })
  const check = (title: string) => {
    const full = writeOffice(file.deck, { copy: 'full', format: 'office', place: undefined })
    if (isRefusal(full)) throw Error(full.message)
    expect(full.ending).toBe('pptm')
    const saved = OfficePackage.open(full.bytes)
    const original = OfficePackage.open(input)
    expect(checkPackage(saved)).toEqual([])
    expect(saved.bytes(control)).toEqual(original.bytes(control))
    expect(saved.bytes(data)).toEqual(bytesOfText(marker))
    expect(saved.relations(control)).toEqual(original.relations(control))
    const first = file.deck.slides[0]
    if (first === undefined) throw Error('Missing slide')
    const binding = saved.relations(first.path).find((r) => r.type === rel)
    expect(binding).toMatchObject({ external: false, target: control })
    const text = slideText(full.bytes, 1)
    expect(text).toContain(title)
    expect(text).toContain('Private label')
    expect(text).toContain('r:id="' + String(binding?.id) + '"')
    expect(openSnapshot(opened(full.bytes, 'again.pptm').snapshot).slides).toHaveLength(3)
  }
  check('Revised')
  const back = file.shared.accept(done.undo, undefined, {}, 'undo')
  if ('refusal' in back) throw Error(back.refusal.message)
  check('Revenue grew 12%')
  const again = file.shared.accept(back.undo, undefined, {}, 'undo')
  if ('refusal' in again) throw Error(again.refusal.message)
  check('Revised')
})

it('F05 removes inactive controls, private labels and stored data from viewer presentations [cap:SL-60]', () => {
  const deck = openSnapshot(opened(sample(true), 'test.pptm').snapshot)
  const clean = writeOffice(openSnapshot(snapshotFor(deck, 'viewer')), {
    copy: 'clean',
    format: 'office',
    place: undefined,
  })
  if (isRefusal(clean)) throw Error(clean.message)
  expect(clean.ending).toBe('pptx')
  expect(checkPackage(OfficePackage.open(clean.bytes))).toEqual([])
  for (const value of [marker, 'Private label', 'activeX', 'p:control ', rel])
    expect(partsWith(clean.bytes, value)).toEqual([])
  expect(opened(clean.bytes, 'safe.pptx').notes).not.toContain(notice)
})

it('F10 warns once about inert controls independently of macros without exposing labels or stored data [cap:SL-60]', () => {
  const plain = filled()
  plain.does({ edit: 'setText', at: 'Slide 1/Title 1', text: 'ActiveX controls' })
  expect(opened(asFile(plain.deck), 'normal.pptx').notes).not.toContain(notice)
  for (const macro of [false, true]) {
    const notes = opened(sample(macro), macro ? 'test.pptm' : 'test.pptx').notes
    expect(notes.filter((note) => note.includes('ActiveX'))).toEqual([notice])
    expect(notes.some((note) => note.includes('macros'))).toBe(macro)
    for (const value of [marker, 'Private label']) expect(notes.join(' ')).not.toContain(value)
  }
})
