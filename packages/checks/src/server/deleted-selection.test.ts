import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { idIn, listIn } from './test-office.ts'

it('M01 labels only the erased selection as deleted and reverses the full thread with its exact quote [cap:DO-58]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme } = files
    const id = idIn(await boss.do('create', { type: 'document', title: 'Margin', in: acme.shared }))
    const at = 'paragraph 1',
      quote = 'paragraph 1 "48.2"',
      deleted = 'A place that was deleted'
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Gross 48.2 before tax' }] }])
    await boss.edit(id, [{ edit: 'addComment', at: quote, text: 'Amount?' }])
    const comments = async (place?: string) =>
      listIn(
        await boss.read(id, { what: 'comments', ...(place === undefined ? {} : { place }) }),
        'comments',
        Schema.Struct({
          id: Schema.String,
          place: Schema.String,
          text: Schema.String,
          replyTo: Schema.optional(Schema.String),
        }),
      ).toSorted((a, b) => a.text.localeCompare(b.text))
    const [root] = await comments()
    if (root === undefined) throw new Error('Missing thread')
    await boss.edit(id, [
      { edit: 'replyToComment', comment: root.id, text: 'Confirmed' },
      { edit: 'addComment', at, text: 'Overall' },
    ])
    const before = await comments()
    expect(before.map((c) => [c.text, c.place])).toEqual([
      ['Amount?', quote],
      ['Confirmed', quote],
      ['Overall', at],
    ])
    expect(before[1]?.replyTo).toBe(root.id)
    const after = before.map((c) => (c.place === quote ? { ...c, place: deleted } : c))
    const change = await boss.edit(id, [{ edit: 'setText', at, part: { from: 6, to: 10 }, text: '' }])
    expect(await comments()).toEqual(after)
    expect(await comments(at)).toEqual(before.slice(2))
    const undo = await boss.do('undo', { of: [idIn(change, 'change')] })
    expect(await comments()).toEqual(before)
    await boss.do('undo', { of: [idIn(undo, 'change')] })
    expect(await comments()).toEqual(after)
    await boss.edit(id, [{ edit: 'setText', at, part: { from: 6, to: 6 }, text: '48.2' }])
    expect(await comments()).toEqual(after)
  } finally {
    await files.close()
  }
}, 120000)
