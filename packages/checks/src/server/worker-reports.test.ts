import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { WorkerPool } from '@office/server'

it('T14 keeps worker code out of a damaged file report and handles the next file [cap:WORK-H1]', async () => {
  const reports: string[] = []
  const pool = new WorkerPool({
    entry: new URL('./notes-worker.ts', import.meta.url),
    report: (error) => {
      reports.push(String(error))
    },
    workers: 1,
    megabytes: 512,
  })
  const open = (name: string) =>
    pool.run(
      'begin',
      {
        type: 'document',
        from: { kind: 'office', name, bytes: new TextEncoder().encode('Budget') },
        now: '2026-12-21T00:00:00Z',
      },
      ['acme'],
    )
  try {
    const result = await open('throws.txt')
    expect(result).toMatchObject({ refused: 'invalid' })
    expect(isRefusal(result) && result.message.includes('damaged')).toBe(true)
    expect(reports).toHaveLength(1)
    const report = reports[0] ?? ''
    expect(report.includes('An unforeseen part')).toBe(true)
    expect(report.includes('data:text/javascript')).toBe(false)
    expect(report.length).toBeLessThan(4096)
    expect(await open('next.txt')).toMatchObject({ notes: ['Read as plain lines'] })
  } finally {
    await pool.close()
  }
})
