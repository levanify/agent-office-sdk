import { spawn } from 'node:child_process'

export interface Ran { readonly code: number; readonly out: string; readonly tookTooLong: boolean }
interface Wishes { readonly in?: string; readonly env?: Readonly<Record<string, string>>; readonly minutes?: number; readonly says?: string; readonly shows?: boolean }

export function run(command: string, args: readonly string[], { in: cwd, env, minutes = 10, says, shows = false }: Wishes = {}): Promise<Ran> {
  return new Promise((done, failed) => {
    const limit = AbortSignal.timeout(minutes * 60_000), parts: string[] = []
    const child = spawn(command, args, { cwd, env: env ?? process.env, detached: true, signal: limit, killSignal: 'SIGKILL', stdio: ['pipe', 'pipe', 'pipe'] })
    const keep = (part: string): void => { parts.push(part); if (shows) process.stdout.write(part) }
    const stopAll = (): void => { if (child.pid !== undefined) try { process.kill(-child.pid, 'SIGKILL') } catch (error) { if (!String(error).includes('ESRCH') && !String(error).includes('EPERM')) failed(error instanceof Error ? error : new Error(String(error))) } }
    child.stdout.setEncoding('utf8').on('data', keep)
    child.stderr.setEncoding('utf8').on('data', keep)
    child.stdin.on('error', (error) => { if (!String(error).includes('EPIPE')) failed(error) })
    child.stdin.end(says ?? '')
    child.on('error', (error) => { if (limit.aborted) return; failed(error) })
    child.on('exit', stopAll)
    child.on('close', (code) => { done({ code: code ?? 1, out: parts.join(''), tookTooLong: limit.aborted }) })
  })
}
export async function must(command: string, args: readonly string[], wishes: Wishes = {}): Promise<string> {
  const ran = await run(command, args, wishes)
  if (ran.code !== 0) throw new Error(`${command} ${args.slice(0, 4).join(' ')} did not succeed:\n${ran.out.slice(-2_000)}`)
  return ran.out
}
