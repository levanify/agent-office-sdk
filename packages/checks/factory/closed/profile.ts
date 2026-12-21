export interface Openings { readonly folder: string; readonly libraries: string; readonly runtime: string; readonly sources?: readonly string[]; readonly directories?: readonly string[]; readonly doors: readonly number[]; readonly database?: number; readonly models?: string }

const readOnly = ['/System', '/usr', '/bin', '/Library/Fonts', '/private/var/db/timezone', '/private/var/db/dyld'], single = ['/', '/dev/null', '/dev/zero', '/dev/random', '/dev/urandom', '/private/etc/localtime', '/private/etc/hosts', '/private/etc/ssl/openssl.cnf']
const text = (path: string): string => { if (/["\\\n]/.test(path)) throw new Error('This path cannot be written into a profile'); return `"${path}"` }
const below = (paths: readonly string[]): string => paths.map((path) => `(subpath ${text(path)})`).join(' ')

export function profile({ folder, libraries, runtime, doors, database, models, sources = [], directories = [] }: Openings): string {
  const code = below([folder, libraries, runtime, ...sources]), ports = doors.map((port) => `"localhost:${port}"`)
  return [
    '(version 1)', '(deny default)', '(allow process-fork)',
    `(allow process-exec ${code} ${below(['/bin', '/usr/bin'])})`,
    '(allow signal (target same-sandbox))', '(allow process-info* (target same-sandbox))', '(allow ipc-posix-sem)',
    '(allow sysctl-read (sysctl-name-prefix "hw.") (sysctl-name-prefix "kern.os") (sysctl-name "kern.hostname" "kern.version" "kern.maxfilesperproc" "kern.argmax" "kern.usrstack64" "kern.secure_kernel" "kern.ngroups" "kern.boottime" "sysctl.proc_translated" "vm.loadavg"))',
    `(allow file-read* ${below(readOnly)} ${single.map((path) => `(literal ${text(path)})`).join(' ')})`,
    `(allow file-read* ${code}${models === undefined ? '' : ` ${below([models])}`})`,
    `(allow file-map-executable ${code} ${below(['/System', '/usr'])})`,
    `(allow file-read-metadata ${[folder, libraries, runtime, ...sources, ...(models === undefined ? [] : [models])].map((path) => `(path-ancestors ${text(path)})`).join(' ')} (literal "/tmp") (literal "/var") (literal "/etc"))`,
    ...directories.map((path) => `(allow file-read* (literal ${text(path)}))`),
    '(allow file-write-data (literal "/dev/null"))', `(allow file-write* ${below([folder])})`,
    ...(ports.length === 0 ? [] : [`(allow network-bind network-inbound ${ports.map((p) => `(local ip ${p})`).join(' ')})`, `(allow network-outbound ${ports.map((p) => `(remote ip ${p})`).join(' ')})`]),
    ...(database === undefined ? [] : [`(allow network-outbound (remote ip "localhost:${database}"))`]),
  ].join('\n')
}
