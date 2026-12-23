import { readdirSync, readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'

const folder = fileURLToPath(new URL('../../../../reference/apache-poi/test-data/slideshow/', import.meta.url)),
  shared = 12
const unreadable: Readonly<Record<string, readonly string[]>> = {
  'has a password': [
    'Password_Protected-56-hello.ppt',
    'Password_Protected-hello.ppt',
    'Password_Protected-np-hello.ppt',
    'cryptoapi-proc2356.ppt',
    'ppt_with_png_encrypted.ppt',
  ],
  'PowerPoint 95': ['pp40only.ppt'],
  'old or a locked': [
    'clusterfuzz-testcase-minimized-POIFuzzer-5681320547975168.ppt',
    'clusterfuzz-testcase-minimized-POIFuzzer-6411649193738240.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-4838893004128256.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-5231088823566336.ppt',
  ],
  '97–2003 file is damaged': [
    '2cade576206d5bf9a89479446973deeda5a9b549.ppt',
    '57272_corrupted_usereditatom.ppt',
    '60f557c0a46bcb0068b1c3e15589dac383307bc8.ppt',
    '62d2ecd89aeb715b07072d4f8a8734f4dbeb5c10.ppt',
    '6afff8111a22b118d1ed4eba5007c153de0b0ad7.ppt',
    '7ffe3cabb976ebc593dfe2f9461bdeac980a626c.ppt',
    'PPT95.ppt',
    'bug56240.ppt',
    'cf5f6fde99a8b3ea5a4946c258b7abad6f30b0c5.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-4630915954114560.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-6028723156746240.ppt',
  ],
  'This file is damaged': [
    'clusterfuzz-testcase-minimized-POIFileHandlerFuzzer-5802475696488448.ppt',
    'clusterfuzz-testcase-minimized-POIFuzzer-5429732352851968.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-4624961081573376.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-4983252485210112.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-5018229722382336.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-5306877435838464.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-5962760801091584.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-6032591399288832.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-6192650357112832.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-6360479850954752.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-6416153805979648.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-6614960949821440.ppt',
    'clusterfuzz-testcase-minimized-POIHSLFFuzzer-6710128412590080.ppt',
  ],
}
const reasons: ReadonlyMap<string, string> = new Map(
  Object.entries(unreadable).flatMap(([reason, names]) => names.map((name) => [name, reason] as const)),
)
export const publicFile = (name: string): Uint8Array => new Uint8Array(readFileSync(folder + name))
export const publicPpt: readonly string[] = readdirSync(folder)
  .filter((name) => /\.ppt$/i.test(name))
  .sort()
export const whyUnreadable = (name: string): string => reasons.get(name) ?? 'opened'
export const readable: readonly string[] = publicPpt.filter((name) => !reasons.has(name))
const slowest = '23884_defense_FINAL_OOimport_edit.ppt',
  slow: readonly string[] = [
    '53446.ppt',
    'customGeo.ppt',
    '42474-2.ppt',
    'missing_core_records.ppt',
    'br.com.diversas.palestras_Nelson_20-_20Temas_20Diversos_20XXXVI_pmrg_462538ba7a204-programa_alianca_12-04-2007.ppt',
    'iisd_report.ppt',
    '42486.ppt',
    'npe.ppt',
    '37625.ppt',
    'bug58733_671884.ppt',
    'bug58718_008558.ppt',
  ],
  dealt: readonly string[] = [...slow, ...publicPpt.filter((name) => name !== slowest && !slow.includes(name))]
export const pptGroups: readonly (readonly [group: number, names: readonly string[]])[] = [
  [1, [slowest]],
  ...Array.from({ length: shared }, (_, at) => [at + 2, dealt.filter((_name, n) => n % shared === at)] as const),
]
