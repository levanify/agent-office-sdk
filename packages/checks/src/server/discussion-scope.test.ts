import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, joins, listIn, type Caller } from './test-office.ts'

async function discussions() {
  const files = await openFiles()
  try {
    const { boss, acme, office, origin } = files
    const id = await sheetWith(boss, 'Discussion', [[1]], acme.shared)
    const reviewer = await agentOf(await joins(office, acme, 'reader', 'commenter'))
    await boss.edit(id, [{ edit: 'addSheet', name: 'Other' }])
    await boss.edit(id, [
      { edit: 'addComment', at: 'Sheet1!A1', text: 'Data' },
      { edit: 'addComment', at: 'Sheet1!J50', text: 'Future' },
      { edit: 'addComment', at: 'Other!A1', text: 'Other sheet' },
    ])
    const read = (who: Caller, place?: string) =>
      who.send('fetch', { id, what: 'comments', ...(place === undefined ? {} : { place }) })
    return {
      close: files.close,
      read,
      callers: [reviewer, overHttp(reviewer, origin).caller, overMcp(reviewer, origin)],
    }
  } catch (error) {
    await files.close()
    throw error
  }
}
it('P05 S26 refuses an invalid or ambiguous cell instead of returning unrelated workbook discussions [cap:SH-64] [cap:ACTION-FETCH]', async () => {
  const files = await discussions()
  try {
    for (const who of files.callers)
      for (const place of ['Missing!A1', 'A1', 'Sheet1!#REF!']) {
        const result = await files.read(who, place)
        expect(isRefusal(result) ? result.refused : listIn(result, 'comments', Schema.Unknown).length).toBe('invalid')
        expect(result).not.toHaveProperty('comments')
      }
  } finally {
    await files.close()
  }
}, 120000)
it('P05 S26 finds discussions on otherwise blank cells when reading an entire sheet [cap:SH-64] [cap:ACTION-FETCH]', async () => {
  const files = await discussions()
  try {
    for (const who of files.callers) {
      const texts = async (place?: string) =>
        listIn(good(await files.read(who, place)), 'comments', Schema.Struct({ text: Schema.String }))
          .map((c) => c.text)
          .toSorted()
      expect(await texts()).toEqual(['Data', 'Future', 'Other sheet'])
      expect(await texts('Sheet1!J50')).toEqual(['Future'])
      expect(await texts('Sheet1')).toEqual(['Data', 'Future'])
      expect(await texts('Other')).toEqual(['Other sheet'])
      expect(await texts('Other!A2:B4')).toEqual([])
    }
  } finally {
    await files.close()
  }
}, 120000)
