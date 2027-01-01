import { spawn } from 'node:child_process'
import { once } from 'node:events'
import { expect, it } from 'vitest'

const endOf = async (close: string) => {
  const program = `import { Effect } from 'effect'
    import { untilStopped } from ${JSON.stringify(new URL('./run.ts', import.meta.url).href)}
    untilStopped(${close})
    setInterval(() => undefined, 1000)
    process.stdout.write('ready')`
  const its = spawn(process.execPath, ['--no-env-file', '--no-install', '-e', program], { cwd: import.meta.dirname })
  const ended: Promise<readonly unknown[]> = once(its, 'exit')
  let told = ''
  its.stderr.on('data', (piece: Buffer) => {
    told += piece.toString()
  })
  await Promise.race([once(its.stdout, 'data'), ended])
  its.kill('SIGTERM')
  const [code] = await ended
  return { code, told }
}

it('V01 ends with 1 and says why when the office cannot close, and with 0 when it can [cap:WORK-H4]', async () => {
  const broken = await endOf("Effect.die(new Error('The database does not close'))")
  expect(broken.code).toBe(1)
  expect(broken.told).toContain('The database does not close')
  expect(await endOf('Effect.void')).toEqual({ code: 0, told: '' })
})
