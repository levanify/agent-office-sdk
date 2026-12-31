import { isRefusal, placeFrom, type RawEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import { checkOrder, type Sight } from './numbered-places.ts'

describe('which place was read', () => {
  const original: readonly string[] = ['p_revenue', 'p_costs', 'p_outlook']
  const shifted: readonly string[] = ['p_cover', ...original]
  const read: Sight = { revision: 0, number: 1, behind: 0n, marks: original, own: false }
  const own: Sight = { revision: 1, number: 2, behind: 2n, marks: [], own: true }
  const title: RawEdit = { edit: 'setText', at: 'Slide 2/Title 1', text: 'Costs 2027' }

  it('E03 rejects a changed slide number anywhere in the batch and leaves an old base for normal rebasing [cap:ACTION-EDIT]', () => {
    const file = order([original, shifted])
    expect(checkOrder(file, [read], 1, [{ edit: 'setText', at: 'Slide 4/Title 1' }, title])).toMatchObject({
      refused: 'changed_since',
    })
    const safe = checkOrder(file, [read], 0, [title])
    expect(isRefusal(safe) ? safe : safe()).toEqual(['Slides 1–3 are now 2–4.'])
  })
  it('E03 accepts a shift made by this request without absorbing a previous shift made by someone else [cap:ACTION-EDIT]', () => {
    expect(isRefusal(checkOrder(order([original, shifted]), [read, own], 1, [title]))).toBe(false)
    const both = order([original, shifted, [...shifted, 'p_new']])
    expect(checkOrder(both, [read, { ...own, revision: 2 }], 2, [title])).toMatchObject({ refused: 'changed_since' })
  })
  it('E03 checks chart parents, slide lists and insertion points but ignores address-like text [cap:ACTION-EDIT]', () => {
    const file = order([original, shifted])
    for (const e of [
      { edit: 'setChartData', chart: 'Slide 2/Chart' },
      { edit: 'moveSlides', slides: ['Slide 2'] },
      { edit: 'addSlide', where: { after: 'Slide 2' } },
    ]) {
      expect(checkOrder(file, [read], 1, [e])).toMatchObject({ refused: 'changed_since' })
    }
    expect(isRefusal(checkOrder(file, [read], 1, [{ ...title, at: 'p_costs/Title 1', text: 'Slide 2' }]))).toBe(false)
  })
  it('E03 uses only the positions a later read actually showed and rejects conflicting parallel reads [cap:ACTION-EDIT]', () => {
    const file = order([original, shifted]),
      fresh = { ...read, revision: 1, number: 2, behind: 2n, marks: shifted }
    expect(isRefusal(checkOrder(file, [read, fresh], 1, [title]))).toBe(false)
    for (const later of [
      { ...fresh, behind: 0n },
      { ...fresh, marks: ['p_costs'] },
    ]) {
      expect(checkOrder(file, [read, later], 1, [title])).toMatchObject({ refused: 'changed_since' })
    }
  })
  it('E03 reports two shifts and stays silent when an insertion was undone [cap:ACTION-EDIT]', () => {
    const file = order([original, shifted, ['p_new', ...shifted]])
    const no = checkOrder(file, [read], 2, [title])
    expect(isRefusal(no) ? no.message : '').toContain('Slide 4')
    const back = checkOrder(order([original, shifted, original]), [read], 2, [title])
    expect(isRefusal(back) ? back : back()).toEqual([])
  })
  it('E03 protects a new slide from a later move by another person [cap:ACTION-EDIT]', () => {
    const file = order([original, shifted, ['p_new', ...shifted]])
    expect(
      checkOrder(file, [read, { ...own, marks: ['p_cover'] }], 2, [{ ...title, at: 'Slide 1/Title 1' }]),
    ).toMatchObject({ refused: 'changed_since' })
  })
})
it('E03 checks the far end of a range even when the first cell stayed put [cap:ACTION-EDIT]', () => {
  const a = placeFrom('w_plan/r_1/c_1'),
    b = placeFrom('w_plan/r_2/c_1'),
    inserted = placeFrom('w_plan/r_3/c_1')
  let rows = [a, inserted, b]
  const file = {
    type: 'spreadsheet' as const,
    shownAt: (key: string) => rows.flatMap((place, i) => (place === key ? ['Plan!A' + (i + 1)] : []))[0],
    placeOf: (at: string) => (/^Plan!A[1-3]$/.test(at) ? rows[Number(at.at(-1)) - 1] : undefined),
    asOf: <T>(at: number, run: () => T): T => {
      const last = rows
      rows = at === 0 ? [a, b] : last
      try {
        return run()
      } finally {
        rows = last
      }
    },
  }
  const read: Sight = { number: 1, revision: 0, behind: 0n, marks: [a, b], own: false }
  const no = checkOrder(file, [read], 1, [{ edit: 'clearCells', range: 'Plan!A1:A2', what: 'content' }])
  expect(isRefusal(no) ? no.message : '').toContain('Plan!A2 has moved to Plan!A3')
})
it('E03 detects a shifted paragraph but leaves the same words in a text field alone [cap:ACTION-EDIT]', () => {
  const old = placeFrom('k_old'),
    added = placeFrom('k_added')
  let before = false
  const file = {
    type: 'document' as const,
    shownAt: (key: string) => (key === old && !before ? 'paragraph 2' : 'paragraph 1'),
    placeOf: () => (before ? old : added),
    asOf: <T>(at: number, run: () => T): T => {
      before = at === 0
      try {
        return run()
      } finally {
        before = false
      }
    },
  }
  const read: Sight = { number: 1, revision: 0, behind: 0n, marks: [old], own: false }
  const no = checkOrder(file, [read], 1, [{ edit: 'setText', at: 'paragraph 1', text: 'Wrong' }])
  expect(isRefusal(no) ? no.message : '').toContain('now paragraph 2')
  expect(isRefusal(checkOrder(file, [read], 1, [{ edit: 'setText', at: old, text: 'paragraph 1' }]))).toBe(false)
})
function order(versions: readonly (readonly string[])[]) {
  let slides = versions.at(-1) ?? []
  const placeOf = (at: string) => {
    const key = slides[Number(at.slice(6)) - 1]
    return key === undefined ? undefined : placeFrom(key)
  }
  return {
    type: 'deck' as const,
    placeOf,
    shownAt: (key: string) => (slides.includes(key) ? 'Slide ' + (slides.indexOf(key) + 1) : undefined),
    asOf: <T>(at: number, run: () => T): T => {
      const last = slides
      slides = versions[at] ?? []
      try {
        return run()
      } finally {
        slides = last
      }
    },
  }
}
